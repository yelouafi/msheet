// @vitest-environment jsdom
import {toolbarTools} from "./workbook-toolbar-test-helpers";
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
afterEach(() => {cleanup(); vi.restoreAllMocks();});
it("duplicates a selected image from the localized workspace control and undoes it", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 12}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.execute({kind: "image.create", definition: {sheetId: "sheet-1", name: "Logo", zIndex: 1,
    anchor: {cell: {row: 2, col: 2}, offsetX: 0, offsetY: 0, width: 120, height: 80}, image: {contentType: "image/png", data: "AQ=="}}});
  session.selectSheetObject("object-1");
  const onError = vi.fn(), view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="fr"
    viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} onError={onError} />);
  const before = session.snapshot().workbook.document();
  fireEvent.click(toolbarTools(view.container).getByRole("button", {name: "Dupliquer l’objet"}));
  await waitFor(() => expect(session.snapshot().workbook.object("object-2")).toMatchObject({name: "Logo Copy", anchor: {offsetX: 24, offsetY: 24}}));
  expect(session.snapshot().selectedSheetObjectId).toBe("object-2");
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect(onError).not.toHaveBeenCalled();
  await act(async () => {view.unmount(); controller.dispose(); session.dispose();});
});
