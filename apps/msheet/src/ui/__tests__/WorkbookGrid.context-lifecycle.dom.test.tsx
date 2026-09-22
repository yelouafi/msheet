// @vitest-environment jsdom
import {useLayoutEffect} from "react";
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookGrid} from "../WorkbookGrid";
afterEach(() => {cleanup(); vi.restoreAllMocks();});

it("keeps a menu requested after the grid layout is committed", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {
    get(target, key) {return Reflect.get(target, key) ?? (() => {});},
    set(target, key, value) {return Reflect.set(target, key, value);},
  });
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), onError = vi.fn();
  const controller = new WorkbookInteractionController(session, onError);
  function Host() {
    // The browser can deliver an event after layout but before passive effects.
    useLayoutEffect(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]')!;
      fireEvent.contextMenu(grid, {clientX: 60, clientY: 34});
    }, []);
    return <WorkbookGrid session={session} controller={controller}
      viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}}
      onOutcome={() => {}} onError={onError} />;
  }
  try {
    const view = render(<Host />);
    expect(await view.findByRole("menu")).toBeDefined();
    expect(view.getByRole("menuitem", {name: "Copy"})).toBeDefined();
    expect(onError).not.toHaveBeenCalled();
  } finally {cleanup(); controller.dispose(); session.dispose();}
});


it.each(["resize", "scroll"] as const)("handles %s while menu preparation is pending", async kind => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {
    get(target, key) {return Reflect.get(target, key) ?? (() => {});},
    set(target, key, value) {return Reflect.set(target, key, value);},
  });
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 100, cols: 10}, () => {}), onError = vi.fn();
  const controller = new WorkbookInteractionController(session, onError);
  let release!: () => void, ready!: () => void;
  const gate = new Promise<void>(resolve => {release = resolve;});
  const prepared = new Promise<void>(resolve => {ready = resolve;});
  const hostSession = {...session, async prepareContextMenu(...args: Parameters<typeof session.prepareContextMenu>) {
    const result = await session.prepareContextMenu(...args); ready(); await gate; return result;
  }};
  const grid = (width: number, height: number) => <WorkbookGrid session={hostSession} controller={controller}
    viewport={{width, height, scrollLeft: 0, scrollTop: 0}} onOutcome={() => {}} onError={onError} />;
  try {
    const view = render(grid(600, 300)), root = view.getByTestId("workbook-grid");
    fireEvent.contextMenu(root, {clientX: 60, clientY: 34});
    await act(async () => {await prepared;});
    if (kind === "resize") view.rerender(grid(400, 220));
    else fireEvent.wheel(root, {deltaY: 24});
    await act(async () => {release();});
    if (kind === "scroll") expect(view.queryByRole("menu")).toBeNull();
    else {
      await view.findByRole("menu");
      view.rerender(grid(200, 150));
      const menu = view.getByRole("menu");
      expect(menu.style.width).toBe("192px"); expect(menu.style.maxHeight).toBe("142px");
      fireEvent.wheel(root, {deltaY: 24});
      await waitFor(() => expect(view.queryByRole("menu")).toBeNull());
    }
    expect(onError).not.toHaveBeenCalled();
  } finally {release(); cleanup(); controller.dispose(); session.dispose();}
});
