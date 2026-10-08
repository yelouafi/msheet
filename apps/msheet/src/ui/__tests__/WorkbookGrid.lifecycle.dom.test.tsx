// @vitest-environment jsdom
import {StrictMode} from "react";
import {act, cleanup, fireEvent, render} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Grid lifecycle must not load the retired engine");});
vi.mock("../../store/spreadsheet-store", () => {throw Error("Grid lifecycle must not load the retired store");});
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookGrid} from "../WorkbookGrid";
afterEach(() => {cleanup(); vi.restoreAllMocks();});
const viewport = {width: 320, height: 500, scrollLeft: 0, scrollTop: 0};
function canvas() {
  const fillText = vi.fn();
  const context = new Proxy({fillText, measureText: (text: string) => ({width: text.length * 8})}, {
    get(target, key) {return Reflect.get(target, key) ?? (() => {});},
    set(target, key, value) {return Reflect.set(target, key, value);},
  });
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  return fillText;
}
function trackedSession(error: (error: unknown) => void) {
  const owner = createWorkbookSession({rows: 20, cols: 4}, error);
  const listeners = new Set<Parameters<WorkbookSession["subscribe"]>[0]>();
  const session: WorkbookSession = {...owner, subscribe(listener) {
    listeners.add(listener); const detach = owner.subscribe(listener);
    return () => {listeners.delete(listener); detach();};
  }};
  return {owner, session, listeners, controller: new WorkbookInteractionController(owner, error)};
}
it("detaches old session invalidation when rebinding or disposing", async () => {
  const paint = canvas(), error = vi.fn(), first = trackedSession(error), second = trackedSession(error);
  const element = (target: typeof first) => <StrictMode><WorkbookGrid session={target.session} controller={target.controller}
    viewport={viewport} onOutcome={() => {}} onError={error} /></StrictMode>;
  try {
    await first.owner.pasteText("First workbook"); await second.owner.pasteText("Second workbook");
    const view = render(element(first));
    expect(first.listeners.size).toBeGreaterThan(0);
    expect(paint.mock.calls.some(call => call[0] === "First workbook")).toBe(true);
    paint.mockClear(); view.rerender(element(second));
    expect(first.listeners.size).toBe(0); expect(second.listeners.size).toBeGreaterThan(0);
    expect(paint.mock.calls.some(call => call[0] === "Second workbook")).toBe(true);
    paint.mockClear();
    await act(async () => {await first.owner.pasteText("Detached workbook");});
    expect(paint).not.toHaveBeenCalled();
    await act(async () => {await second.owner.pasteText("Current workbook");});
    expect(paint.mock.calls.some(call => call[0] === "Current workbook")).toBe(true);
    view.unmount(); expect(second.listeners.size).toBe(0); paint.mockClear();
    await act(async () => {await second.owner.pasteText("Unmounted workbook");});
    expect(paint).not.toHaveBeenCalled(); expect(error).not.toHaveBeenCalled();
  } finally {cleanup(); first.controller.dispose(); second.controller.dispose(); first.owner.dispose(); second.owner.dispose();}
});
it("opens one current context menu, closes it and discards it when the owner changes", async () => {
  canvas(); const error = vi.fn(), first = trackedSession(error), second = trackedSession(error);
  const element = (target: typeof first) => <WorkbookGrid session={target.session} controller={target.controller}
    viewport={viewport} onOutcome={() => {}} onError={error} />;
  try {
    const view = render(element(first)), before = first.owner.snapshot().workbook;
    expect(view.queryByRole("menu")).toBeNull();
    fireEvent.contextMenu(view.getByTestId("workbook-grid"), {clientX: 62, clientY: 48});
    const menu = await view.findByRole("menu", {name: "Cell actions"});
    expect(menu.style.left).toBe("62px"); expect(menu.style.top).toBe("48px");
    fireEvent.contextMenu(view.getByTestId("workbook-grid"), {clientX: 62, clientY: 48});
    await view.findByRole("menu", {name: "Cell actions"}); expect(view.getAllByRole("menu")).toHaveLength(1);
    fireEvent.keyDown(view.getByRole("menu"), {key: "Escape"});
    expect(view.queryByRole("menu")).toBeNull(); expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
    expect(first.owner.snapshot().workbook).toBe(before);
    fireEvent.contextMenu(view.getByTestId("workbook-grid"), {clientX: 62, clientY: 48});
    await view.findByRole("menu"); view.rerender(element(second));
    expect(view.queryByRole("menu")).toBeNull(); expect(error).not.toHaveBeenCalled();
  } finally {cleanup(); first.controller.dispose(); second.controller.dispose(); first.owner.dispose(); second.owner.dispose();}
});
it("routes keyboard and wheel events only to the current grid and preserves child input events", async () => {
  canvas(); const error = vi.fn(), first = trackedSession(error), second = trackedSession(error);
  const element = (target: typeof first) => <WorkbookGrid session={target.session} controller={target.controller}
    viewport={viewport} onOutcome={() => {}} onError={error} />;
  try {
    const view = render(element(first)); let root = view.getByTestId("workbook-grid");
    fireEvent.keyDown(root, {key: "ArrowDown"}); await act(async () => {});
    expect(first.owner.snapshot().selection.activeCell.row).toBe(1);
    view.rerender(element(second)); root = view.getByTestId("workbook-grid");
    fireEvent.keyDown(root, {key: "ArrowDown"}); await act(async () => {});
    expect(first.owner.snapshot().selection.activeCell.row).toBe(1);
    expect(second.owner.snapshot().selection.activeCell.row).toBe(1);
    const input = document.createElement("input"); root.append(input);
    expect(fireEvent.keyDown(input, {key: "ArrowDown"})).toBe(true);
    const clipboardData = {types: ["text/plain"], getData: vi.fn(() => "child text"), setData: vi.fn()};
    expect(fireEvent.copy(input, {clipboardData})).toBe(true);
    expect(fireEvent.cut(input, {clipboardData})).toBe(true);
    expect(fireEvent.paste(input, {clipboardData})).toBe(true);
    expect(clipboardData.getData).not.toHaveBeenCalled(); expect(clipboardData.setData).not.toHaveBeenCalled();
    expect(second.owner.snapshot().selection.activeCell.row).toBe(1);
    expect(fireEvent.wheel(root, {deltaY: 24, ctrlKey: true})).toBe(true);
    expect(fireEvent.wheel(root, {deltaY: 24})).toBe(false);
    input.remove(); view.unmount();
    const snapshot = second.owner.snapshot();
    expect(fireEvent.wheel(root, {deltaY: 24})).toBe(true);
    fireEvent.keyDown(root, {key: "ArrowDown"}); await act(async () => {});
    expect(second.owner.snapshot()).toBe(snapshot); expect(error).not.toHaveBeenCalled();
  } finally {cleanup(); first.controller.dispose(); second.controller.dispose(); first.owner.dispose(); second.owner.dispose();}
});

it("does not prepare an absent context target or open a rejected context menu", async () => {
  canvas(); const error = vi.fn(), target = trackedSession(error), outcome = vi.fn();
  const rejected = {status: "rejected" as const, code: "editingUnavailable", message: "A cell edit is still committing."};
  const prepare = vi.spyOn(target.session, "prepareContextMenu").mockResolvedValue(rejected);
  try {
    const view = render(<WorkbookGrid session={target.session} controller={target.controller}
      viewport={viewport} onOutcome={outcome} onError={error} />);
    const root = view.getByTestId("workbook-grid"), before = target.owner.snapshot();
    fireEvent.contextMenu(root, {clientX: -10, clientY: -10});
    await act(async () => {});
    expect(prepare).not.toHaveBeenCalled(); expect(view.queryByRole("menu")).toBeNull();
    fireEvent.contextMenu(root, {clientX: 62, clientY: 48});
    await act(async () => {});
    expect(prepare).toHaveBeenCalledTimes(1);
    expect(outcome).toHaveBeenCalledWith(rejected);
    expect(view.queryByRole("menu")).toBeNull();
    expect(target.owner.snapshot()).toBe(before); expect(error).not.toHaveBeenCalled();
  } finally {cleanup(); target.controller.dispose(); target.owner.dispose();}
});
