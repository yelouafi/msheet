// @vitest-environment jsdom
// Merging from Format > Merge cells (the toolbar merge controls left with the overflow): the confirmation, stale
// confirmations and merges that discard nothing.
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession, getWorkbookToolbarMergeReadModel} from "@msheet/session";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {runAppMenuCommand} from "./workbook-toolbar-test-helpers";
afterEach(() => {cleanup(); vi.restoreAllMocks();});

async function mount(setup: (session: ReturnType<typeof createWorkbookSession>) => Promise<void> | void) {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await setup(session);
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}}
    viewport={{width: 800, height: 400, scrollLeft: 0, scrollTop: 0}} />);
  /** Runs a menu command and lets it settle (the menu runs one command at a time). */
  const menu = async (id: string) => {runAppMenuCommand(view.container, id); await act(async () => {});};
  return {session, view, menu, dispose: () => act(async () => {view.unmount(); controller.dispose(); session.dispose();})};
}
const merged = (session: ReturnType<typeof createWorkbookSession>) => getWorkbookToolbarMergeReadModel(session.snapshot()).hasMerge;

it("requires confirmation to discard content and undo restores it", async () => {
  const {session, view, menu, dispose} = await mount(async session => {await session.pasteText("1\t2"); session.goTo("A1:B1");});
  try {
    await menu("merge-all");
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("2");
    fireEvent.click(within(view.getByRole("dialog", {name: "Merge cells"})).getByRole("button", {name: "Cancel"}));
    await waitFor(() => expect(view.queryByRole("dialog")).toBeNull()); expect(merged(session)).toBe(false);
    await menu("merge-all");
    fireEvent.click(view.getByRole("button", {name: "Merge and discard contents"}));
    await waitFor(() => expect(view.queryByRole("dialog")).toBeNull()); expect(merged(session)).toBe(true);
    await act(async () => {await session.undo();}); expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("2");
  } finally {await dispose();}
});

it("rejects a stale confirmation without discarding newer cell content", async () => {
  const {session, view, menu, dispose} = await mount(async session => {await session.pasteText("1\t2"); session.goTo("A1:B1");});
  try {
    await menu("merge-all");
    await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "newer"}]});});
    fireEvent.click(view.getByRole("button", {name: "Merge and discard contents"}));
    await waitFor(() => expect(within(view.getByRole("dialog", {name: "Merge cells"})).getByRole("alert")).toBeTruthy());
    expect(merged(session)).toBe(false);
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("newer");
  } finally {await dispose();}
});

it("merges without a prompt when nothing is discarded and splits from the same menu", async () => {
  const {session, view, menu, dispose} = await mount(session => {session.goTo("A1:B2");});
  try {
    await menu("merge-horizontal");
    await waitFor(() => expect(merged(session)).toBe(true));
    expect(view.queryByRole("dialog")).toBeNull();
    await menu("split-cells");
    await waitFor(() => expect(merged(session)).toBe(false));
  } finally {await dispose();}
});
