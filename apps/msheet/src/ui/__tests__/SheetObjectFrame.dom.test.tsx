// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {useSyncExternalStore} from "react";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "@msheet/renderer";
import {WorkbookChartOverlay} from "../WorkbookChartOverlay";
import {WorkbookImageOverlay} from "../WorkbookImageOverlay";
import {WorkbookSlicerOverlay} from "../WorkbookSlicerOverlay";

// Chart, image and slicer overlays share SheetObjectFrame + usePointerGesture: each kind gets the same gesture rules
// (one entry per gesture, exact undo, Escape and lost capture cancel with no entry) and keeps its own keyboard rules.
beforeEach(() => vi.stubGlobal("PointerEvent", class extends MouseEvent {
  readonly pointerId: number;
  constructor(type: string, init: PointerEventInit = {}) {super(type, init); this.pointerId = init.pointerId ?? 1;}
}));
afterEach(() => {cleanup(); vi.unstubAllGlobals();});

const ANCHOR = {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100};
const MOVED = {cell: {row: 1, col: 3}, offsetX: 50, offsetY: 0, width: 200, height: 100};
const RESIZED = {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 250, height: 130};
const viewport = {width: 800, height: 450, scrollLeft: 0, scrollTop: 0};

async function slicerSession() {
  const session = createWorkbookSession({rows: 20, cols: 15}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}]});
  await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 10, col: 10},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}});
  await session.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Amounts", zIndex: 0, anchor: ANCHOR,
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1"]}}});
  return session;
}

const kinds = [
  {kind: "chart", testId: "workbook-chart", async create() {
    const session = createWorkbookSession({rows: 20, cols: 15}, () => {});
    await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Drag", zIndex: 1, anchor: ANCHOR, chart: {type: "column"}}});
    return session;
  }, Overlay({session, focus}: {session: WorkbookSession; focus: () => void}) {
    const frame = createWorkbookGridFrame(useSyncExternalStore(session.subscribe, session.snapshot), viewport);
    return <WorkbookChartOverlay frame={frame} model={frame.charts} applyAnchor={command => session.execute(command).then(() => {})}
      deleteObject={command => {void session.execute(command);}} openPivotReport={() => {}} selectObject={id => session.selectSheetObject(id)} returnFocusToGrid={focus} />;
  }},
  {kind: "image", testId: "workbook-image", async create() {
    const session = createWorkbookSession({rows: 20, cols: 15}, () => {});
    await session.execute({kind: "image.create", definition: {sheetId: "sheet-1", name: "Logo", zIndex: 1, anchor: ANCHOR,
      image: {contentType: "image/png", data: "iVBORw0KGgo=", title: "Company", description: "Company logo"}}});
    return session;
  }, Overlay({session, focus}: {session: WorkbookSession; focus: () => void}) {
    const frame = createWorkbookGridFrame(useSyncExternalStore(session.subscribe, session.snapshot), viewport);
    return <WorkbookImageOverlay frame={frame} model={frame.images} applyAnchor={command => session.execute(command).then(() => {})}
      deleteObject={command => {void session.execute(command);}} selectObject={id => session.selectSheetObject(id)} returnFocusToGrid={focus} />;
  }},
  {kind: "slicer", testId: "workbook-slicer", create: slicerSession, Overlay({session, focus}: {session: WorkbookSession; focus: () => void}) {
    const frame = createWorkbookGridFrame(useSyncExternalStore(session.subscribe, session.snapshot), viewport);
    return <WorkbookSlicerOverlay frame={frame} model={frame.slicers} applyAnchor={command => session.execute(command).then(() => {})}
      dispatchCommand={command => {void session.execute(command);}} selectObject={id => session.selectSheetObject(id)} returnFocusToGrid={focus} />;
  }},
] as const;

describe.each(kinds)("$kind frame", ({kind, testId, create, Overlay}) => {
  async function setup() {
    const session = await create(), focus = vi.fn();
    session.clearHistory();
    const view = render(<Overlay session={session} focus={focus} />), root = view.getByTestId(`${testId}-object-1`);
    // Slicers move from their header; charts and images from anywhere on the object.
    const grip = kind === "slicer" ? view.getByTestId("workbook-slicer-drag-object-1") : root;
    return {session, focus, view, root, grip, anchor: () => session.snapshot().workbook.object("object-1")?.anchor,
      depth: () => session.snapshot().history.undoDepth};
  }
  const drag = (f: Awaited<ReturnType<typeof setup>>, pointerId: number) => {
    fireEvent.pointerDown(f.grip, {button: 0, pointerId, clientX: 320, clientY: 15});
    fireEvent.pointerMove(f.root, {pointerId, clientX: 370, clientY: 39});
    expect(f.root.style.left).toBe("350px");
  };

  it("moves and resizes with one history entry each and exact undo", async () => {
    const f = await setup();
    try {
      expect(f.root.style.left).toBe("300px");
      drag(f, 1);
      fireEvent.pointerUp(f.root, {pointerId: 1, clientX: 370, clientY: 39});
      await waitFor(() => expect(f.anchor()).toEqual(MOVED));
      expect(f.depth()).toBe(1);
      await act(() => f.session.undo());
      expect(f.anchor()).toEqual(ANCHOR); expect(f.root.style.left).toBe("300px");
      fireEvent.pointerDown(f.grip, {button: 0, pointerId: 2, clientX: 320, clientY: 15});
      fireEvent.pointerDown(f.view.getByTestId(`${testId}-resize-object-1-se`), {button: 0, pointerId: 3, clientX: 500, clientY: 100});
      fireEvent.pointerUp(f.root, {pointerId: 2, clientX: 320, clientY: 15});
      fireEvent.pointerDown(f.view.getByTestId(`${testId}-resize-object-1-se`), {button: 0, pointerId: 3, clientX: 500, clientY: 100});
      fireEvent.pointerMove(f.root, {pointerId: 3, clientX: 550, clientY: 130});
      expect(f.root.style.width).toBe("250px"); expect(f.anchor()).toEqual(ANCHOR);
      fireEvent.pointerUp(f.root, {pointerId: 3, clientX: 550, clientY: 130});
      await waitFor(() => expect(f.anchor()).toEqual(RESIZED));
      expect(f.depth()).toBe(1);
      await act(() => f.session.undo());
      expect(f.anchor()).toEqual(ANCHOR); expect(f.root.style.width).toBe("200px");
    } finally {f.session.dispose();}
  });

  it("commits once when lost capture follows pointerup", async () => {
    const f = await setup();
    try {
      drag(f, 1);
      fireEvent.pointerUp(f.root, {pointerId: 1, clientX: 370, clientY: 39});
      fireEvent.lostPointerCapture(f.root, {pointerId: 1});
      await waitFor(() => expect(f.anchor()).toEqual(MOVED));
      await act(async () => {await Promise.resolve();});
      expect(f.depth()).toBe(1); expect(f.root.style.left).toBe("350px");
    } finally {f.session.dispose();}
  });

  it("cancels on Escape mid-drag with no history entry, then deselects and returns focus to the grid", async () => {
    const f = await setup();
    try {
      drag(f, 1);
      expect(f.session.snapshot().selectedSheetObjectId).toBe("object-1");
      fireEvent.keyDown(f.root, {key: "Escape"});
      expect(f.root.style.left).toBe("300px");
      fireEvent.pointerUp(f.root, {pointerId: 1, clientX: 370, clientY: 39});
      await act(async () => {await Promise.resolve();});
      expect(f.anchor()).toEqual(ANCHOR); expect(f.depth()).toBe(0);
      expect(f.session.snapshot().selectedSheetObjectId).toBeNull(); expect(f.focus).toHaveBeenCalledOnce();
    } finally {f.session.dispose();}
  });

  it("cancels when pointer capture is lost mid-drag", async () => {
    const f = await setup();
    try {
      drag(f, 1);
      fireEvent.lostPointerCapture(f.root, {pointerId: 2});
      expect(f.root.style.left).toBe("350px");
      fireEvent.lostPointerCapture(f.root, {pointerId: 1});
      expect(f.root.style.left).toBe("300px");
      fireEvent.pointerUp(f.root, {pointerId: 1, clientX: 370, clientY: 39});
      await act(async () => {await Promise.resolve();});
      expect(f.anchor()).toEqual(ANCHOR); expect(f.depth()).toBe(0);
      expect(f.session.snapshot().selectedSheetObjectId).toBe("object-1");
    } finally {f.session.dispose();}
  });

  it("drops an in-flight gesture when the layout key changes or the object is deselected", async () => {
    const f = await setup();
    try {
      const interruptions: [string, () => unknown][] = [
        ["layout key", () => f.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 15, col: 12, input: "x"}]})],
        ["deselect", () => f.session.selectSheetObject(null)],
      ];
      expect(interruptions).toHaveLength(2);
      for (const [, interrupt] of interruptions) {
        drag(f, 1);
        await act(async () => {await interrupt();});
        expect(f.root.style.left).toBe("300px");
        const depth = f.depth();
        fireEvent.pointerUp(f.root, {pointerId: 1, clientX: 370, clientY: 39});
        await act(async () => {await Promise.resolve();});
        expect(f.anchor()).toEqual(ANCHOR); expect(f.depth()).toBe(depth); expect(f.root.style.left).toBe("300px");
      }
      expect(f.session.snapshot().workbook.cell("sheet-1", {row: 15, col: 12})?.input).toBe("x");
    } finally {f.session.dispose();}
  });

  it("keeps the kind's Delete behavior", async () => {
    const f = await setup();
    try {
      fireEvent.pointerDown(f.grip, {button: 0, pointerId: 1, clientX: 320, clientY: 15});
      fireEvent.pointerUp(f.root, {pointerId: 1, clientX: 320, clientY: 15});
      if (kind === "slicer") {
        // Delete inside slicer content (a member button) does not delete the slicer.
        fireEvent.keyDown(f.view.getByRole("button", {name: "3"}), {key: "Delete"});
        expect(f.session.snapshot().workbook.object("object-1")).toBeDefined(); expect(f.focus).not.toHaveBeenCalled();
      }
      fireEvent.keyDown(f.root, {key: "Delete"});
      await waitFor(() => expect(f.view.queryByTestId(`${testId}-object-1`)).toBeNull());
      expect(f.focus).toHaveBeenCalledOnce(); expect(f.depth()).toBe(1);
      await act(() => f.session.undo());
      expect(f.anchor()).toEqual(ANCHOR);
    } finally {f.session.dispose();}
  });
});

it("leaves focus on a slicer member when focusing it selects the slicer, and Delete there keeps the slicer", async () => {
  const session = await slicerSession(), focus = vi.fn();
  try {
    session.selectSheetObject(null); session.clearHistory();
    const Overlay = kinds[2].Overlay;
    const view = render(<Overlay session={session} focus={focus} />);
    expect(view.getByTestId("workbook-slicer-object-1").dataset.selected).toBeUndefined();
    const member = view.getByRole("button", {name: "3"});
    act(() => member.focus());
    expect(session.snapshot().selectedSheetObjectId).toBe("object-1");
    expect(view.getByTestId("workbook-slicer-object-1").dataset.selected).toBe("true");
    expect(document.activeElement).toBe(member);
    for (const key of ["Delete", "Backspace"]) fireEvent.keyDown(member, {key});
    await act(async () => {await Promise.resolve();});
    expect(session.snapshot().workbook.object("object-1")?.anchor).toEqual(ANCHOR);
    expect(session.snapshot().history.undoDepth).toBe(0); expect(focus).not.toHaveBeenCalled();
    expect(document.activeElement).toBe(member);
  } finally {session.dispose();}
});
