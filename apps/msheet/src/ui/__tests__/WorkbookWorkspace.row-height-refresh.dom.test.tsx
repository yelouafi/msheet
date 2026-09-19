// @vitest-environment jsdom
import {afterEach, expect, it, vi} from "vitest";
import {act, cleanup, render, waitFor} from "@testing-library/react";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("@msheet/workbook", () => {throw Error("Current reflow must not load the legacy engine.");});
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current reflow must not load the legacy store.");});
afterEach(() => {cleanup(); vi.restoreAllMocks();});

it("measures existing content on mount and font completion without adding user history", async () => {
  mockGridLayout();
  const originalFonts = Object.getOwnPropertyDescriptor(document, "fonts");
  const fonts = Object.assign(new EventTarget(), {ready: Promise.resolve()});
  Object.defineProperty(document, "fonts", {configurable: true, value: fonts});
  let measuredHeight = 52;
  const originalRect = HTMLElement.prototype.getBoundingClientRect;
  vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function (this: HTMLElement) {
    if (this.dataset.autofitMeasure) return {x: 0, y: 0, width: 92, height: measuredHeight, left: 0, top: 0, right: 92, bottom: measuredHeight, toJSON: () => ({})};
    return originalRect.call(this);
  });
  const error = vi.fn(), session = createWorkbookSession({rows: 10, cols: 5}, error);
  const controller = new WorkbookInteractionController(session, error);
  const height = () => session.snapshot().workbook.sheet("sheet-1").rowHeights[0];
  try {
    await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Existing wrapped text"}]});
    await session.formatSelection({wrapStyle: "wrap"}); await session.clearHistory();
    expect(height()).toBeUndefined();
    const mounted = render(<WorkbookWorkspace session={session} controller={controller} onError={error}
      viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
    await waitFor(() => expect(height()).toBe(52));
    expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
    const baseline = session.snapshot().workbook.document();
    await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Edited wrapped text"}]});});
    measuredHeight = 72;
    let finishFontLoad!: () => void;
    fonts.ready = new Promise<void>(resolve => {finishFontLoad = resolve;});
    act(() => {fonts.dispatchEvent(new Event("loading"));});
    expect(height()).toBe(52);
    await act(async () => {finishFontLoad();});
    await waitFor(() => expect(height()).toBe(72));
    expect(session.snapshot().history).toEqual({undoDepth: 1, redoDepth: 0});
    const edited = session.snapshot().workbook.document();
    const revision = session.snapshot().workbook.revision;
    act(() => {fonts.dispatchEvent(new Event("loadingdone"));});
    await act(async () => {await new Promise(resolve => setTimeout(resolve, 20));});
    expect(session.snapshot().workbook.revision).toBe(revision);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual({...baseline, results: {...baseline.results, automaticRows: [{sheetId: "sheet-1", row: 0, baseSize: null, size: 72}]}, sheets: {...baseline.sheets,
      "sheet-1": {...baseline.sheets["sheet-1"], rowHeights: {0: 72}}}});
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(edited);
    fonts.ready = new Promise<void>(resolve => {finishFontLoad = resolve;});
    act(() => {fonts.dispatchEvent(new Event("loading"));});
    mounted.unmount(); finishFontLoad();
    measuredHeight = 92; fonts.dispatchEvent(new Event("loadingdone"));
    await new Promise(resolve => setTimeout(resolve, 0));
    expect(height()).toBe(72);
    expect(document.querySelector('[data-autofit-measure="true"]')).toBeNull();
    expect(error).not.toHaveBeenCalled();
  } finally {
    cleanup(); controller.dispose(); session.dispose();
    if (originalFonts) Object.defineProperty(document, "fonts", originalFonts);
    else Reflect.deleteProperty(document, "fonts");
  }
});
