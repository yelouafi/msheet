// @vitest-environment jsdom
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {act, within} from "@testing-library/react";
import {createRoot} from "react-dom/client";
import type {ReactElement} from "react";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {LIBRARY_STORAGE_KEY} from "../browser-persistence/workbook-library";
import {mockGridLayout} from "../ui/__tests__/grid-canvas-dom-test-harness";
import {seedLibrary} from "./workbook-library-test-storage";

import {mountWorkbookWorkspace} from "../mount-workbook-workspace";

let dispose: (() => void) | undefined, element: HTMLDivElement | undefined, session: WorkbookSession;
beforeEach(() => {
  localStorage.clear(); mockGridLayout();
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
const packs = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const stored = () => localStorage.getItem(LIBRARY_STORAGE_KEY)!;

it("opens a stale autosave recomputed with no notice and no write; the first edit saves a strictly reloadable copy", async () => {
  const source = createWorkbookSession({rows: 20, cols: 10, ...packs}, () => {});
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+1"}]});
  const text = new TextDecoder().decode((await new RuntimeMsheetFormatAdapter(packs).export(source.snapshot().workbook.document())).bytes); source.dispose();
  const staleText = text.replace('"value":{"kind":"number","value":2}', '"value":{"kind":"number","value":99}');
  expect(staleText).not.toBe(text);
  await seedLibrary(staleText);
  const before = stored();
  const writes = vi.spyOn(Storage.prototype, "setItem");
  const screen = await mount();
  expect(screen.queryByTestId("unopenable-workbook-notice")).toBeNull();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 2});
  await new Promise(resolve => setTimeout(resolve, 50));
  expect(stored()).toBe(before);
  expect(writes.mock.calls.filter(([key]) => key === LIBRARY_STORAGE_KEY)).toHaveLength(0);
  writes.mockClear();
  await act(async () => {expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "7"}]})).status).toBe("committed");});
  await vi.waitFor(() => expect(stored()).not.toBe(before));
  const record = JSON.parse(stored()).workbooks[0] as {document: string};
  const {document} = await new RuntimeMsheetFormatAdapter(packs).import(new TextEncoder().encode(record.document));
  const reloaded = loadWorkbookRuntime(document, packs, error => {throw error;});
  if (reloaded.status !== "loaded") throw new Error(`Strict reload rejected: ${JSON.stringify(reloaded)}`);
  expect(reloaded.report).toMatchObject({changedCells: 0, resourceErrors: 0, semanticsChanged: false});
  expect(reloaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 2});
  reloaded.runtime.dispose();
});
