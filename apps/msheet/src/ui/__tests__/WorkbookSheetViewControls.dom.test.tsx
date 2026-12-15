// @vitest-environment jsdom
// Freeze panes and gridlines from the View menu (the toolbar freeze select and gridlines checkbox left with the overflow).
import {act, cleanup, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession, getWorkbookToolbarSheetViewReadModel} from "@msheet/session";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {appMenuItem, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
afterEach(() => {cleanup(); vi.restoreAllMocks();});

async function mount(setup: (session: ReturnType<typeof createWorkbookSession>) => Promise<unknown> | unknown) {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await setup(session);
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}}
    viewport={{width: 800, height: 400, scrollLeft: 0, scrollTop: 0}} />);
  const menu = async (id: string) => {runAppMenuCommand(view.container, id); await act(async () => {});};
  /** Reads a View command's state, then closes the menu again. */
  const item = (id: string) => {
    const element = appMenuItem(view.container, id) as HTMLButtonElement, state = {checked: element.getAttribute("aria-checked"), disabled: element.disabled};
    view.container.querySelector<HTMLElement>('[aria-controls="app-menu-view"]')!.click();
    return state;
  };
  return {session, view, menu, item, dispose: () => act(async () => {view.unmount(); controller.dispose(); session.dispose();})};
}

it("freezes at the active cell, unfreezes, and restores panes through undo", async () => {
  const {session, menu, dispose} = await mount(session => {session.goTo("C3");});
  try {
    await menu("view-freeze-panes");
    await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1")).toMatchObject({frozenRows: 2, frozenColumns: 2}));
    await menu("view-unfreeze");
    await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1")).toMatchObject({frozenRows: 0, frozenColumns: 0}));
    await act(async () => {await session.undo();}); expect(session.snapshot().workbook.sheet("sheet-1")).toMatchObject({frozenRows: 2, frozenColumns: 2});
  } finally {await dispose();}
});

it("toggles sheet-local gridlines and disables view changes while editing", async () => {
  const {session, menu, item, dispose} = await mount(session => session.createSheet("Other"));
  try {
    expect(session.snapshot().activeSheetId).toBe("sheet-2");
    await menu("view-gridlines");
    await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-2").showGridlines).toBe(false));
    expect(session.snapshot().workbook.sheet("sheet-1").showGridlines).toBe(true);
    expect(item("view-gridlines").checked).toBe("false");
    act(() => session.activateSheet("sheet-1")); expect(item("view-gridlines").checked).toBe("true");
    act(() => session.beginEdit());
    expect(item("view-gridlines").disabled).toBe(true);
    const freeze = getWorkbookToolbarSheetViewReadModel(session.snapshot()).freeze;
    expect(freeze.options.map(option => option.enabled)).toEqual([false, false, false, false]);
  } finally {await dispose();}
});
