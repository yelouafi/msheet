// @vitest-environment jsdom
import { StrictMode } from "react";
import { cleanup, render } from "@testing-library/react";
import { afterEach, expect, it, vi } from "vitest";
import { createWorkbookSession } from "@msheet/session";
import { createWorkbookGridFrame } from "@msheet/renderer";
import { WorkbookGridCanvas } from "../WorkbookGridCanvas";
afterEach(() => {cleanup(); vi.restoreAllMocks();});
it("paints captured replacement frames and resizes backing pixels across updates and StrictMode remounts", async () => {
  const fillText = vi.fn(), clearRect = vi.fn();
  const context = new Proxy({fillText, clearRect, measureText: (text: string) => ({width: text.length * 8})}, {
    get(target, key) {return Reflect.get(target, key) ?? (() => {});},
    set(target, key, value) {return Reflect.set(target, key, value);},
  });
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 5, cols: 5}, () => {});
  await session.pasteText("first");
  const viewport = {width: 500, height: 250, scrollLeft: 0, scrollTop: 0};
  const first = createWorkbookGridFrame(session.snapshot(), viewport);
  const {container, rerender} = render(<StrictMode><WorkbookGridCanvas model={first} pixelRatio={2} /></StrictMode>);
  const canvas = container.querySelector("canvas")!;
  expect(canvas.width).toBe(1000); expect(canvas.height).toBe(500);
  expect(fillText.mock.calls.some(call => call[0] === "first")).toBe(true);
  fillText.mockClear();
  await session.selectCell("sheet-1", {row: 1, col: 1});
  const navigated = createWorkbookGridFrame(session.snapshot(), viewport);
  rerender(<StrictMode><WorkbookGridCanvas model={navigated} pixelRatio={2} /></StrictMode>);
  expect(fillText.mock.calls.some(call => call[0] === "first")).toBe(false);
  rerender(<StrictMode><WorkbookGridCanvas model={navigated} pixelRatio={2} paintCacheKey="fonts-loaded" /></StrictMode>);
  expect(fillText.mock.calls.some(call => call[0] === "first")).toBe(true);
  fillText.mockClear();
  await session.selectCell("sheet-1", {row: 0, col: 0});
  await session.pasteText("second");
  const second = createWorkbookGridFrame(session.snapshot(), {...viewport, width: 600});
  rerender(<StrictMode><WorkbookGridCanvas model={second} pixelRatio={1} /></StrictMode>);
  expect(canvas.width).toBe(600); expect(canvas.height).toBe(250);
  expect(fillText.mock.calls.some(call => call[0] === "second")).toBe(true);
  expect(fillText.mock.calls.some(call => call[0] === "first")).toBe(false);
  expect(clearRect).toHaveBeenCalled();
  session.dispose();
});
