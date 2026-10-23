// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {StrictMode, useEffect, useReducer} from "react";
import {afterEach, describe, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {WorkbookChartEditorPanel} from "../WorkbookChartEditorPanel";
import {CommitFieldScopeProvider} from "../kit/use-commit-field";
import {UiLanguageProvider} from "../kit/ui-language";
import {useInspectorPanelScope} from "../inspector-panel-scope";
import {initialSurfaceState, surfaceReducer, type SurfaceAction} from "../surface-state";

afterEach(() => {cleanup(); localStorage.clear(); vi.restoreAllMocks();});
const sheetId = "sheet-1";
type Session = ReturnType<typeof createWorkbookSession>;

async function workbook() {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  for (const [index, title] of ["First", "Second"].entries()) {
    expect((await session.execute({kind: "chart.create", definition: {sheetId, name: `Chart ${index + 1}`, zIndex: index,
      anchor: {cell: {row: 0, col: 4 + index * 6}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {title, source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}}}}})).status)
      .toBe("committed");
  }
  session.selectSheetObject("object-1");
  return session;
}

async function setup() {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get: (target, key) => Reflect.get(target, key) ?? (() => {})});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = await workbook(), controller = new WorkbookInteractionController(session, () => {});
  const view = render(<StrictMode><WorkbookWorkspace session={session} controller={controller} displayLanguage="en"
    viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} onError={() => {}} /></StrictMode>);
  const panel = () => view.getByTestId("chart-editor-panel");
  const title = () => within(panel()).getByTestId("chart-editor-title-input") as HTMLInputElement;
  await waitFor(() => expect(title().value).toBe("First"));
  const chart = (id: string) => session.snapshot().workbook.object(id)?.chart;
  const depth = () => session.snapshot().history.undoDepth;
  const dispose = () => act(async () => {view.unmount(); controller.dispose(); session.dispose();});
  return {session, view, panel, title, chart, depth, dispose};
}

describe("panel drafts in the workspace", () => {
  it("commits a dirty field to its own chart before a rail switch shows the next chart", async () => {
    const {session, view, title, chart, depth, dispose} = await setup();
    try {
      const before = depth();
      fireEvent.change(title(), {target: {value: "Forecast"}});
      act(() => {session.selectSheetObject("object-2");});
      await waitFor(() => expect(title().value).toBe("Second"));
      expect(view.getByTestId("panel-target").textContent).toBe("Chart 2 · Sheet1");
      expect([chart("object-1")?.title, chart("object-2")?.title]).toEqual(["Forecast", "Second"]);
      expect(depth()).toBe(before + 1);
    } finally {await dispose();}
  });

  it("commits a typed data range before a rail switch", async () => {
    const {session, view, panel, title, depth, dispose} = await setup();
    try {
      const before = depth(), range = within(panel()).getByTestId("chart-editor-source-range-input");
      fireEvent.focus(range);
      fireEvent.change(range, {target: {value: "A1:B2"}});
      act(() => {session.selectSheetObject("object-2");});
      await waitFor(() => expect(title().value).toBe("Second"));
      expect(view.getByTestId("panel-target").textContent).toBe("Chart 2 · Sheet1");
      expect(session.snapshot().workbook.object("object-1")?.chart?.source).toEqual({kind: "range", sheetId, orientation: "columns",
        range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}});
      expect(depth()).toBe(before + 1);
    } finally {await dispose();}
  });

  it("blocks a switch while a field is invalid, and lets it proceed after Revert", async () => {
    const {session, view, panel, chart, dispose} = await setup();
    try {
      const document = session.snapshot().workbook.document();
      const minimum = within(panel()).getByTestId("chart-editor-axis-minimum");
      fireEvent.change(minimum, {target: {value: "abc"}});
      act(() => {session.selectSheetObject("object-2");});
      await waitFor(() => expect(view.getByTestId("panel-draft-blocked")).toBeTruthy());
      expect(view.getByTestId("panel-target").textContent).toBe("Chart 1 · Sheet1");
      expect(within(panel()).getByText("Enter a number.")).toBeTruthy();
      expect(session.snapshot().workbook.document()).toEqual(document);
      fireEvent.click(view.getByRole("button", {name: "Revert"}));
      await waitFor(() => expect(view.getByTestId("panel-target").textContent).toBe("Chart 2 · Sheet1"));
      expect(view.queryByTestId("panel-draft-blocked")).toBeNull();
      expect(chart("object-1")?.axes).toBeUndefined();
      expect(session.snapshot().workbook.document()).toEqual(document);
    } finally {await dispose();}
  });

  it("commits a dirty field when the panel is closed, then closes", async () => {
    const {view, title, chart, dispose} = await setup();
    try {
      fireEvent.change(title(), {target: {value: "Closing"}});
      fireEvent.click(view.getByRole("button", {name: "Close inspector"}));
      await waitFor(() => expect(view.queryByTestId("chart-editor-panel")).toBeNull());
      expect(chart("object-1")?.title).toBe("Closing");
    } finally {await dispose();}
  });

  it("discards a draft with a notice when its chart is deleted, dispatching nothing", async () => {
    const {session, view, title, chart, depth, dispose} = await setup();
    try {
      const before = depth();
      fireEvent.change(title(), {target: {value: "Never saved"}});
      await act(async () => {expect((await session.execute({kind: "chart.delete", objectIds: ["object-1"]})).status).toBe("committed");});
      await waitFor(() => expect(view.queryByTestId("chart-editor-panel")).toBeNull());
      expect(view.getByTestId("inspector-notice").textContent).toBe("The edited object no longer exists; your unsaved change was discarded.");
      expect(depth()).toBe(before + 1);
      await act(async () => {await session.undo();});
      expect(chart("object-1")?.title).toBe("First");
      // The notice persists when the inspector switches to a panel again (it no longer clears on an auto-switch).
      await act(async () => {session.selectSheetObject("object-1");});
      await waitFor(() => expect(view.getByTestId("chart-editor-panel")).toBeTruthy());
      expect(view.getByTestId("inspector-notice").textContent).toBe("The edited object no longer exists; your unsaved change was discarded.");
      fireEvent.click(within(view.getByTestId("inspector-notice")).getByRole("button", {name: "Dismiss notification"}));
      expect(view.queryByTestId("inspector-notice")).toBeNull();
    } finally {await dispose();}
  });

  it("closes without a notice when a chart without a draft is deleted", async () => {
    const {session, view, dispose} = await setup();
    try {
      await act(async () => {await session.execute({kind: "chart.delete", objectIds: ["object-1"]});});
      await waitFor(() => expect(view.queryByTestId("chart-editor-panel")).toBeNull());
      expect(view.queryByTestId("inspector-notice")).toBeNull();
    } finally {await dispose();}
  });

  it("restores the exact prior chart object when a live edit is undone", async () => {
    const {session, panel, title, chart, depth, dispose} = await setup();
    try {
      const before = session.snapshot().workbook.object("object-1"), start = depth();
      fireEvent.change(title(), {target: {value: "Live"}});
      fireEvent.keyDown(title(), {key: "Enter"});
      await waitFor(() => expect(chart("object-1")?.title).toBe("Live"));
      await act(async () => {await session.undo();});
      expect(session.snapshot().workbook.object("object-1")).toEqual(before);
      expect(depth()).toBe(start);
      // A slider gesture is one history entry, undone as a whole.
      fireEvent.click(within(panel()).getByTestId("chart-editor-series-toggle-0"));
      const slider = within(panel()).getByTestId("chart-editor-series-fill-transparency-0");
      for (const value of ["10", "20", "35"]) fireEvent.change(slider, {target: {value}});
      fireEvent.pointerUp(slider);
      await waitFor(() => expect(chart("object-1")?.series?.[0]?.style?.fill?.transparency).toBe(0.35));
      expect(depth()).toBe(start + 1);
      await act(async () => {await session.undo();});
      expect(session.snapshot().workbook.object("object-1")).toEqual(before);
    } finally {await dispose();}
  });

  it("commits a second dirty field right after its own pending commit (editor rebase)", async () => {
    const {view, panel, title, chart, depth, dispose} = await setup();
    try {
      const start = depth();
      const minimum = within(panel()).getByTestId("chart-editor-axis-minimum");
      fireEvent.change(title(), {target: {value: "Rebased"}});
      fireEvent.change(minimum, {target: {value: "5"}});
      act(() => {fireEvent.blur(title()); fireEvent.keyDown(minimum, {key: "Enter"});});
      await waitFor(() => expect(chart("object-1")?.axes?.primaryValue?.minimum).toBe(5));
      expect(chart("object-1")?.title).toBe("Rebased");
      expect(depth()).toBe(start + 2);
      expect(view.queryByRole("alert")).toBeNull();
    } finally {await dispose();}
  });
});

describe("panel fields after commits", () => {
  it("show the published value after undo and redo of their own commit", async () => {
    const {session, title, chart, dispose} = await setup();
    try {
      fireEvent.change(title(), {target: {value: "Live"}});
      fireEvent.keyDown(title(), {key: "Enter"});
      await waitFor(() => expect(chart("object-1")?.title).toBe("Live"));
      await act(async () => {await session.undo();});
      expect(chart("object-1")?.title).toBe("First");
      expect(title().value).toBe("First");
      await act(async () => {await session.redo();});
      expect(title().value).toBe("Live");
    } finally {await dispose();}
  });

  it("keep another dirty field in a series row when the series is renamed", async () => {
    const {session, view, panel, chart, dispose} = await setup();
    try {
      fireEvent.click(within(panel()).getByTestId("chart-editor-series-toggle-0"));
      const width = within(panel()).getByTestId("chart-editor-series-line-width-0") as HTMLInputElement;
      fireEvent.change(width, {target: {value: "abc"}});
      const name = within(panel()).getByTestId("chart-editor-series-name-0");
      fireEvent.change(name, {target: {value: "Revenue"}});
      fireEvent.keyDown(name, {key: "Enter"});
      await waitFor(() => expect(chart("object-1")?.series?.[0]?.name).toBe("Revenue"));
      expect(width.isConnected).toBe(true);
      expect(width.value).toBe("abc");
      act(() => {session.selectSheetObject("object-2");});
      await waitFor(() => expect(view.getByTestId("panel-draft-blocked")).toBeTruthy());
      expect(view.getByTestId("panel-target").textContent).toBe("Chart 1 · Sheet1");
    } finally {await dispose();}
  });

  it("settle an equivalent range as unchanged, so the switch proceeds", async () => {
    const {session, view, panel, title, depth, dispose} = await setup();
    try {
      const document = session.snapshot().workbook.document(), before = depth();
      const range = within(panel()).getByTestId("chart-editor-source-range-input");
      fireEvent.focus(range);
      fireEvent.change(range, {target: {value: "$A$1:$B$3"}});
      act(() => {session.selectSheetObject("object-2");});
      await waitFor(() => expect(title().value).toBe("Second"));
      expect(view.queryByTestId("panel-draft-blocked")).toBeNull();
      expect(session.snapshot().workbook.document()).toEqual(document);
      expect(depth()).toBe(before);
    } finally {await dispose();}
  });

  it("commit before a tab change, and an invalid draft keeps its tab with the Fix-or-revert line", async () => {
    const {view, panel, title, chart, dispose} = await setup();
    try {
      const tab = (name: string) => within(panel()).getByRole("tab", {name});
      fireEvent.change(title(), {target: {value: "Tabbed"}});
      fireEvent.click(tab("Customize"));
      await waitFor(() => expect(tab("Customize").getAttribute("aria-selected")).toBe("true"));
      expect(chart("object-1")?.title).toBe("Tabbed");
      const minimum = within(panel()).getByTestId("chart-editor-axis-minimum") as HTMLInputElement;
      fireEvent.change(minimum, {target: {value: "abc"}});
      fireEvent.click(tab("Setup"));
      await waitFor(() => expect(view.getByTestId("panel-draft-blocked")).toBeTruthy());
      expect(tab("Customize").getAttribute("aria-selected")).toBe("true");
      expect(minimum.value).toBe("abc");
      fireEvent.click(view.getByRole("button", {name: "Revert"}));
      expect(view.queryByTestId("panel-draft-blocked")).toBeNull();
      fireEvent.click(tab("Setup"));
      expect(tab("Setup").getAttribute("aria-selected")).toBe("true");
    } finally {await dispose();}
  });
});

describe("workbook undo and redo from panel controls", () => {
  it("runs from a select, and from a text field only without a draft", async () => {
    const {panel, title, chart, dispose} = await setup();
    try {
      const type = within(panel()).getByTestId("chart-editor-type-select");
      fireEvent.change(type, {target: {value: "line"}});
      await waitFor(() => expect(chart("object-1")?.type).toBe("line"));
      expect(fireEvent.keyDown(type, {key: "z", ctrlKey: true})).toBe(false);
      await waitFor(() => expect(chart("object-1")?.type).toBeUndefined());
      expect(fireEvent.keyDown(type, {key: "y", metaKey: true})).toBe(false);
      await waitFor(() => expect(chart("object-1")?.type).toBe("line"));

      fireEvent.change(title(), {target: {value: "Typed"}});
      // A draft keeps the browser's own text undo.
      expect(fireEvent.keyDown(title(), {key: "z", ctrlKey: true})).toBe(true);
      expect(chart("object-1")).toMatchObject({type: "line", title: "First"});
      expect(title().value).toBe("Typed");
      fireEvent.keyDown(title(), {key: "Enter"});
      await waitFor(() => expect(chart("object-1")?.title).toBe("Typed"));
      expect(fireEvent.keyDown(title(), {key: "z", ctrlKey: true})).toBe(false);
      await waitFor(() => expect(chart("object-1")?.title).toBe("First"));
      expect(chart("object-1")?.type).toBe("line");
    } finally {await dispose();}
  });
});

describe("a stale revision on a pending switch", () => {
  // The chart panel reads a frozen snapshot while another edit lands, so its next commit carries a stale revision.
  function Harness({session, dispatchRef}: {session: Session; dispatchRef: {current?: (action: SurfaceAction) => void}}) {
    const [surface, dispatch] = useReducer(surfaceReducer, initialSurfaceState);
    dispatchRef.current = dispatch;
    useEffect(() => {dispatch({type: "selectionChanged", selection: {chartId: "object-1", pivotId: null, slicerId: null}});}, []);
    const scope = useInspectorPanelScope(surface.panel, dispatch);
    const panel = surface.panel;
    return <UiLanguageProvider displayLanguage="en"><CommitFieldScopeProvider value={scope}>
      {panel?.targetId ? <div data-testid="harness-target">{panel.targetId}
        <WorkbookChartEditorPanel session={session} objectId={panel.targetId} onClose={() => dispatch({type: "closePanel"})} returnFocusToGrid={() => {}} />
      </div> : null}
    </CommitFieldScopeProvider></UiLanguageProvider>;
  }

  it("shows the rejection inline, then Escape reverts and the switch proceeds", async () => {
    const session = await workbook();
    let frozen: ReturnType<Session["snapshot"]> | null = null;
    const host = {...session, snapshot: () => frozen ?? session.snapshot()};
    const dispatchRef: {current?: (action: SurfaceAction) => void} = {};
    const view = render(<Harness session={host} dispatchRef={dispatchRef} />);
    try {
      const minimum = await view.findByTestId("chart-editor-axis-minimum");
      fireEvent.change(minimum, {target: {value: "5"}});
      frozen = session.snapshot();
      await act(async () => {await session.execute({kind: "cells.write", sheetId, writes: [{row: 9, col: 0, input: "External"}]});});
      const document = session.snapshot().workbook.document();
      act(() => dispatchRef.current!({type: "selectionChanged", selection: {chartId: "object-2", pivotId: null, slicerId: null}}));
      await waitFor(() => expect(view.getByTestId("panel-draft-blocked")).toBeTruthy());
      expect(view.getByTestId("harness-target").firstChild?.textContent).toBe("object-1");
      expect(minimum.getAttribute("aria-invalid")).toBe("true");
      expect(session.snapshot().workbook.document()).toEqual(document);
      frozen = null;
      fireEvent.keyDown(minimum, {key: "Escape"});
      await waitFor(() => expect(view.getByTestId("harness-target").firstChild?.textContent).toBe("object-2"));
      expect(session.snapshot().workbook.document()).toEqual(document);
    } finally {await act(async () => {view.unmount(); session.dispose();});}
  });
});
