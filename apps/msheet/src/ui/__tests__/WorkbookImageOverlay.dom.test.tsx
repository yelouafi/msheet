// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor, act} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {useSyncExternalStore} from "react";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "@msheet/renderer";
import {WorkbookImageOverlay} from "../WorkbookImageOverlay";
vi.mock("@msheet/workbook", () => {throw Error("Image overlays must not load the legacy engine.");});
vi.mock("../../store/spreadsheet-store", () => {throw Error("Image overlays must not load the legacy store.");});
afterEach(() => {cleanup(); vi.unstubAllGlobals();});
it("renders image metadata, commits movement and resizing, deletes and restores through undo", async () => {
  vi.stubGlobal("PointerEvent", class extends MouseEvent {
    readonly pointerId: number;
    constructor(type: string, init: PointerEventInit = {}) {super(type, init); this.pointerId = init.pointerId ?? 1;}
  });
  const session = createWorkbookSession({rows: 30, cols: 20}, () => {}), focus = vi.fn();
  await session.execute({kind: "image.create", definition: {sheetId: "sheet-1", name: "Logo", zIndex: 1,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    image: {contentType: "image/png", data: "iVBORw0KGgo=", title: "Company", description: "Company logo"}}});
  function Host() {
    const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
    const frame = createWorkbookGridFrame(snapshot, {width: 800, height: 450, scrollLeft: 0, scrollTop: 0});
    return <WorkbookImageOverlay frame={frame} model={frame.images} applyAnchor={command => session.execute(command).then(() => {})}
      deleteObject={command => {void session.execute(command);}} selectObject={id => session.selectSheetObject(id)} returnFocusToGrid={focus} />;
  }
  const view = render(<Host />), root = view.getByTestId("workbook-image-object-1");
  expect(view.getByRole("img", {name: "Company logo"}).getAttribute("src")).toBe("data:image/png;base64,iVBORw0KGgo=");
  expect(view.queryByTestId("chart-render-object-1")).toBeNull();
  fireEvent.pointerDown(root, {button: 0, pointerId: 1, clientX: 320, clientY: 15});
  fireEvent.pointerMove(root, {pointerId: 1, clientX: 370, clientY: 39});
  expect(root.style.left).toBe("350px");
  fireEvent.pointerUp(root, {pointerId: 1, clientX: 370, clientY: 39});
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")?.anchor.cell.row).toBe(1));
  fireEvent.pointerDown(view.getByTestId("workbook-image-resize-object-1-se"), {button: 0, pointerId: 2, clientX: 550, clientY: 124});
  fireEvent.pointerMove(root, {pointerId: 2, clientX: 600, clientY: 154});
  fireEvent.pointerUp(root, {pointerId: 2, clientX: 600, clientY: 154});
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")?.anchor.width).toBe(250));
  fireEvent.keyDown(root, {key: "Delete"});
  await waitFor(() => expect(view.queryByRole("img")).toBeNull());
  expect(focus).toHaveBeenCalledOnce();
  await act(() => session.undo());
  expect(view.getByRole("img", {name: "Company logo"})).toBeTruthy();
  session.dispose();
});
