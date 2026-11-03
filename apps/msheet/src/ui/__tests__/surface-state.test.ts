import {describe, expect, it} from "vitest";
import {applySurfaceAction, blocksWorkspaceShortcuts, initialSurfaceState, surfaceOpens, surfaceReducer, type InspectorSelection,
  type SurfaceAction, type SurfaceModal, type SurfaceState} from "../surface-state";

// The worksheet and selection when the opening command ran (session captureWorkbookConditionalFormatTarget).
const capture = {sheetId: "sheet-1", selection: {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]}};
const none: InspectorSelection = {chartId: null, pivotId: null, slicerId: null};
const run = (...actions: SurfaceAction[]) => actions.reduce(surfaceReducer, initialSurfaceState);
const select = (selection: Partial<InspectorSelection>): SurfaceAction => ({type: "selectionChanged", selection: {...none, ...selection}});
const panelOf = (state: SurfaceState) => state.panel ? {kind: state.panel.kind, targetId: state.panel.targetId} : null;

describe("inspector panel from object selection", () => {
  it("opens the panel of a newly selected chart, pivot or slicer", () => {
    expect(panelOf(run(select({chartId: "chart-1"})))).toEqual({kind: "chart", targetId: "chart-1"});
    expect(panelOf(run(select({pivotId: "pivot-1"})))).toEqual({kind: "pivotTable", targetId: "pivot-1"});
    expect(panelOf(run(select({slicerId: "slicer-1"})))).toEqual({kind: "slicer", targetId: "slicer-1"});
  });

  it("does not reopen a closed panel while its object stays selected", () => {
    for (const selection of [{chartId: "chart-1"}, {pivotId: "pivot-1"}, {slicerId: "slicer-1"}]) {
      const closed = run(select(selection), {type: "closePanel"});
      expect(closed.panel).toBeUndefined();
      expect(surfaceReducer(closed, select(selection))).toBe(closed);
    }
  });

  it("keeps an open panel when its object is deselected", () => {
    expect(panelOf(run(select({chartId: "chart-1"}), select({})))).toEqual({kind: "chart", targetId: "chart-1"});
  });

  it("does not open the pivot panel while a chart or slicer is selected with it", () => {
    expect(panelOf(run(select({chartId: "chart-1", pivotId: "pivot-1"})))).toEqual({kind: "chart", targetId: "chart-1"});
    expect(panelOf(run(select({slicerId: "slicer-1", pivotId: "pivot-1"})))).toEqual({kind: "slicer", targetId: "slicer-1"});
  });

  it("opens the pivot panel once the slicer selected with it is deselected", () => {
    const state = run(select({slicerId: "slicer-1", pivotId: "pivot-1"}), select({pivotId: "pivot-1"}));
    expect(panelOf(state)).toEqual({kind: "pivotTable", targetId: "pivot-1"});
  });

  it("lets a slicer selected in the same change as a chart win, as the effects ran chart, pivot, slicer", () => {
    expect(panelOf(run(select({chartId: "chart-1", slicerId: "slicer-1"})))).toEqual({kind: "slicer", targetId: "slicer-1"});
    // Only the chart changed: the chart panel replaces the slicer panel.
    const state = run(select({slicerId: "slicer-1"}), select({slicerId: "slicer-1", chartId: "chart-1"}));
    expect(panelOf(state)).toEqual({kind: "chart", targetId: "chart-1"});
  });

  it("replaces conditional formatting when an object is selected", () => {
    expect(panelOf(run({type: "openConditionalFormat", capture}, select({chartId: "chart-1"})))).toEqual({kind: "chart", targetId: "chart-1"});
  });
});

describe("PivotTable fields command", () => {
  it("opens the pivot panel in place of a chart panel", () => {
    expect(panelOf(run(select({chartId: "chart-1"}), {type: "openPivotFields", pivotId: "pivot-1"}))).toEqual({kind: "pivotTable", targetId: "pivot-1"});
  });

  it("keeps an open slicer panel and shows the pivot panel when the slicer panel closes", () => {
    const fields = run(select({slicerId: "slicer-1", pivotId: "pivot-1"}), {type: "openPivotFields", pivotId: "pivot-1"});
    expect(panelOf(fields)).toEqual({kind: "slicer", targetId: "slicer-1"});
    expect(panelOf(surfaceReducer(fields, {type: "closePanel", kind: "slicer"}))).toEqual({kind: "pivotTable", targetId: "pivot-1"});
  });

  it("closes conditional formatting by applying the selection switch first", () => {
    const overSlicer = run(select({slicerId: "slicer-1", pivotId: "pivot-1"}), {type: "openConditionalFormat", capture}, {type: "openPivotFields", pivotId: "pivot-1"});
    expect(panelOf(overSlicer)).toEqual({kind: "slicer", targetId: "slicer-1"});
    const overNothing = run({type: "openConditionalFormat", capture}, {type: "openPivotFields", pivotId: "pivot-1"});
    expect(panelOf(overNothing)).toEqual({kind: "pivotTable", targetId: "pivot-1"});
  });
});

describe("closing conditional formatting", () => {
  it("shows the selected object's panel once (decided change: not the earlier panel)", () => {
    for (const [selection, expected] of [
      [{chartId: "chart-1"}, {kind: "chart", targetId: "chart-1"}],
      [{pivotId: "pivot-1"}, {kind: "pivotTable", targetId: "pivot-1"}],
      [{slicerId: "slicer-1", pivotId: "pivot-1"}, {kind: "slicer", targetId: "slicer-1"}],
    ] as const) {
      // The user had closed the object's panel before opening conditional formatting.
      const state = run(select(selection), {type: "closePanel"}, {type: "openConditionalFormat", capture});
      expect(panelOf(state)).toEqual({kind: "conditionalFormat", targetId: undefined});
      expect(panelOf(surfaceReducer(state, {type: "closePanel", kind: "conditionalFormat"}))).toEqual(expected);
      expect(panelOf(surfaceReducer(state, {type: "toggleConditionalFormat", capture}))).toEqual(expected);
    }
  });

  it("closes the rail when no object is selected, even if an object panel was open before", () => {
    const state = run(select({chartId: "chart-1"}), {type: "openConditionalFormat", capture}, select({}));
    expect(panelOf(state)).toEqual({kind: "conditionalFormat", targetId: undefined});
    expect(surfaceReducer(state, {type: "closePanel"}).panel).toBeUndefined();
  });

  it("toggles conditional formatting open", () => {
    expect(panelOf(run({type: "toggleConditionalFormat", capture}))).toEqual({kind: "conditionalFormat", targetId: undefined});
  });
});

describe("table design panel", () => {
  it("opens only explicitly, for the table it was opened on, and closes the rail", () => {
    const open = run({type: "openTableDesign", tableId: "table-1"});
    expect(open.panel).toEqual({kind: "table", targetId: "table-1", collapsed: false});
    // Object selection changes that select nothing leave it bound.
    expect(surfaceReducer(open, select({}))).toEqual({...open, selection: none});
    expect(surfaceReducer(open, {type: "openTableDesign", tableId: "table-2"}).panel).toEqual({kind: "table", targetId: "table-2", collapsed: false});
    expect(surfaceReducer(open, {type: "closePanel", kind: "table"}).panel).toBeUndefined();
  });

  it("is not replaced by an object selection or another table while it holds a draft", () => {
    const dirty = run({type: "openTableDesign", tableId: "table-1"}, {type: "setPanelDirty", kind: "table", targetId: "table-1", dirty: true});
    const waiting = surfaceReducer(dirty, {type: "openTableDesign", tableId: "table-2"});
    expect(waiting.panel).toEqual({kind: "table", targetId: "table-1", collapsed: false, dirty: true, pendingExit: {next: {kind: "table", targetId: "table-2"}}});
    const clean = surfaceReducer(waiting, {type: "setPanelDirty", kind: "table", targetId: "table-1", dirty: false});
    expect(clean.panel).toEqual({kind: "table", targetId: "table-2", collapsed: false});
    // A lost target discards the draft and closes at once.
    expect(surfaceReducer(dirty, {type: "closePanel", kind: "table", discard: true}).panel).toBeUndefined();
  });
});

describe("panel collapse", () => {
  it("resets when the panel kind or target changes and survives reopening the same panel", () => {
    const collapsed = run(select({chartId: "chart-1"}), {type: "setPanelCollapsed", collapsed: true});
    expect(collapsed.panel?.collapsed).toBe(true);
    expect(surfaceReducer(collapsed, select({chartId: "chart-2"})).panel).toEqual({kind: "chart", targetId: "chart-2", collapsed: false});
    expect(surfaceReducer(collapsed, select({pivotId: "pivot-1"})).panel).toEqual({kind: "pivotTable", targetId: "pivot-1", collapsed: false});
    // Re-selecting the same chart after deselecting it keeps the rail collapsed.
    expect(surfaceReducer(surfaceReducer(collapsed, select({})), select({chartId: "chart-1"})).panel?.collapsed).toBe(true);
    const cf = run({type: "openConditionalFormat", capture}, {type: "setPanelCollapsed", collapsed: true});
    expect(surfaceReducer(cf, {type: "openConditionalFormat", capture}).panel).toEqual({kind: "conditionalFormat", collapsed: true, capture});
  });

  it("ignores a collapse change with no panel", () => {
    expect(surfaceReducer(initialSurfaceState, {type: "setPanelCollapsed", collapsed: true})).toBe(initialSurfaceState);
  });

  it("ignores a close for a panel of another kind", () => {
    const state = run(select({chartId: "chart-1"}));
    expect(surfaceReducer(state, {type: "closePanel", kind: "slicer"})).toBe(state);
  });
});

describe("modal slot", () => {
  it("rejects opening a modal while another is open and leaves the state unchanged", () => {
    const state = run({type: "openModal", modal: {id: "createTable"}});
    const result = applySurfaceAction(state, {type: "openModal", modal: {id: "removeDuplicates"}});
    expect(result.rejected).toBe("modalOpen");
    expect(result.state).toBe(state);
    expect(applySurfaceAction(state, {type: "openModal", modal: {id: "createTable"}}).rejected).toBe("modalOpen");
  });

  it("accepts an explicit replacement of a listed modal only", () => {
    const series = run({type: "openModal", modal: {id: "series"}});
    expect(applySurfaceAction(series, surfaceOpens.goToShortcut())).toEqual({state: {...series, modal: {id: "goTo"}}});
    const table = run({type: "openModal", modal: {id: "createTable"}});
    expect(applySurfaceAction(table, surfaceOpens.goToShortcut())).toEqual({state: table, rejected: "modalOpen"});
    expect(applySurfaceAction(table, surfaceOpens.goToButton()).rejected).toBe("modalOpen");
  });

  it("opens data validation as an inspector panel beside any modal and the Find card", () => {
    const open = (targetId: string): SurfaceAction => ({type: "openDataValidation", targetId});
    for (const id of ["goTo", "series", "settings", "createTable"] as const) {
      const state = run({type: "openCard", card: {kind: "find", args: {mode: "find"}}}, {type: "openModal", modal: {id}});
      const next = applySurfaceAction(state, open("selection-1"));
      expect(next.rejected).toBeUndefined();
      expect(next.state).toMatchObject({modal: {id}, card: {kind: "find"}, panel: {kind: "dataValidation", targetId: "selection-1", collapsed: false}});
    }
    // Each open captures a new target: it replaces a clean panel, waits behind a dirty one, and closing hands the rail
    // back to the selected object's panel.
    expect(panelOf(run(open("selection-1"), open("selection-2")))).toEqual({kind: "dataValidation", targetId: "selection-2"});
    const held = run(select({chartId: "chart-1"}), open("selection-1"), {type: "setPanelDirty", kind: "dataValidation", targetId: "selection-1", dirty: true},
      open("selection-2"));
    expect(held.panel).toMatchObject({kind: "dataValidation", targetId: "selection-1", dirty: true, pendingExit: {next: {kind: "dataValidation", targetId: "selection-2"}}});
    expect(panelOf(surfaceReducer(held, {type: "closePanel", kind: "dataValidation", discard: true}))).toEqual({kind: "chart", targetId: "chart-1"});
    expect(panelOf(run(select({pivotId: "pivot-1"}), open("selection-1"), {type: "closeTop"}))).toEqual({kind: "pivotTable", targetId: "pivot-1"});
    expect(panelOf(run(open("selection-1"), {type: "openPivotFields", pivotId: "pivot-1"}))).toEqual({kind: "pivotTable", targetId: "pivot-1"});
  });

  it("opens the named-range manager as an inspector panel that a dirty draft holds, and hands the rail back on close", () => {
    const open: SurfaceAction = {type: "openNamedRanges"};
    const beside = applySurfaceAction(run({type: "openModal", modal: {id: "goTo"}}), open);
    expect(beside.rejected).toBeUndefined();
    expect(beside.state).toMatchObject({modal: {id: "goTo"}, panel: {kind: "namedRanges", collapsed: false}});
    // Opening it again while it is shown keeps the same panel state.
    const shown = run(open);
    expect(surfaceReducer(shown, open)).toBe(shown);
    const held = run(select({chartId: "chart-1"}), open, {type: "setPanelDirty", kind: "namedRanges", dirty: true}, {type: "openDataValidation", targetId: "selection-1"});
    expect(held.panel).toMatchObject({kind: "namedRanges", dirty: true, pendingExit: {next: {kind: "dataValidation", targetId: "selection-1"}}});
    expect(panelOf(surfaceReducer(held, {type: "setPanelDirty", kind: "namedRanges", dirty: false}))).toEqual({kind: "dataValidation", targetId: "selection-1"});
    expect(panelOf(run(select({chartId: "chart-1"}), open, {type: "closePanel", kind: "namedRanges"}))).toEqual({kind: "chart", targetId: "chart-1"});
    expect(panelOf(run(open, {type: "openPivotFields", pivotId: "pivot-1"}))).toEqual({kind: "pivotTable", targetId: "pivot-1"});
  });

  it("closes Find when Go to opens and keeps it next to other modals", () => {
    const find = run({type: "openCard", card: {kind: "find", args: {mode: "replace"}}});
    expect(surfaceReducer(find, surfaceOpens.goToShortcut())).toMatchObject({modal: {id: "goTo"}, card: undefined});
    expect(surfaceReducer(find, surfaceOpens.goToButton())).toMatchObject({modal: {id: "goTo"}, card: undefined});
    expect(surfaceReducer(find, {type: "openModal", modal: {id: "createTable"}})).toMatchObject({modal: {id: "createTable"}, card: {kind: "find", args: {mode: "replace"}}});
  });

  it("keeps modal arguments", () => {
    expect(run({type: "openModal", modal: {id: "cellShift", args: {mode: "delete"}}}).modal).toEqual({id: "cellShift", args: {mode: "delete"}});
    expect(run({type: "openModal", modal: {id: "protection", args: {mode: "cells"}}}).modal).toEqual({id: "protection", args: {mode: "cells"}});
    expect(run({type: "openModal", modal: {id: "note", args: {mode: "view"}}}).modal).toEqual({id: "note", args: {mode: "view"}});
  });

  it("closes only the named modal", () => {
    const state = run({type: "openModal", modal: {id: "goTo"}});
    expect(surfaceReducer(state, {type: "closeModal", id: "series"})).toBe(state);
    expect(surfaceReducer(state, {type: "closeModal", id: "goTo"}).modal).toBeUndefined();
    expect(surfaceReducer(state, {type: "closeModal"}).modal).toBeUndefined();
  });
});

describe("selection during a reference pick", () => {
  it("suspends selection-driven panel switching while a field picks, and resumes from the selection recorded before", () => {
    const pivot = run(select({pivotId: "pivot-1"}));
    expect(panelOf(pivot)).toEqual({kind: "pivotTable", targetId: "pivot-1"});
    // Picking cells of another report or a chart neither switches the panel nor records the picked selection.
    for (const selection of [{pivotId: "pivot-2"}, {chartId: "chart-1"}, {slicerId: "slicer-1"}]) {
      const picking: SurfaceAction = {type: "selectionChanged", selection: {...none, ...selection}, referencePicking: true};
      expect(surfaceReducer(pivot, picking)).toBe(pivot);
    }
    // The pick restores the prior selection: nothing changes then either.
    expect(surfaceReducer(pivot, select({pivotId: "pivot-1"}))).toBe(pivot);
    expect(panelOf(surfaceReducer(pivot, select({pivotId: "pivot-2"})))).toEqual({kind: "pivotTable", targetId: "pivot-2"});
  });

  it("protects only an open panel: with none open (a modal's pick, or a pick left behind) selection still opens panels", () => {
    const picking: SurfaceAction = {type: "selectionChanged", selection: {...none, chartId: "chart-1"}, referencePicking: true};
    expect(panelOf(surfaceReducer(initialSurfaceState, picking))).toEqual({kind: "chart", targetId: "chart-1"});
  });
});

describe("collapsed modal (picking strip)", () => {
  const collapse = (collapsed: boolean, id: SurfaceModal["id"] = "pivotCreation"): SurfaceAction => ({type: "setModalCollapsed", id, collapsed});
  it("collapses and expands only the open modal, keeping its slot", () => {
    const open = run({type: "openModal", modal: {id: "pivotCreation"}});
    const collapsed = surfaceReducer(open, collapse(true));
    expect(collapsed).toEqual({...open, modalCollapsed: true});
    expect(surfaceReducer(collapsed, collapse(true))).toBe(collapsed);
    expect(surfaceReducer(collapsed, collapse(false))).toEqual(open);
    expect("modalCollapsed" in surfaceReducer(collapsed, collapse(false))).toBe(false);
    // A stale report from another modal, or with no modal open, changes nothing.
    expect(surfaceReducer(open, collapse(true, "createTable"))).toBe(open);
    expect(surfaceReducer(initialSurfaceState, collapse(true))).toBe(initialSurfaceState);
  });

  it("never carries the collapsed mode to a closed or replacing modal", () => {
    const collapsed = run({type: "openModal", modal: {id: "goTo"}}, collapse(true, "goTo"));
    expect(collapsed.modalCollapsed).toBe(true);
    expect(surfaceReducer(collapsed, {type: "closeModal", id: "goTo"}).modalCollapsed).toBeUndefined();
    expect(surfaceReducer(collapsed, {type: "closeTop"})).toMatchObject({modal: undefined});
    expect(surfaceReducer(collapsed, {type: "closeTop"}).modalCollapsed).toBeUndefined();
    expect(surfaceReducer(collapsed, surfaceOpens.goToShortcut())).toEqual({finder: false, selection: none, modal: {id: "goTo"}, card: undefined});
    expect(surfaceReducer(collapsed, surfaceOpens.findShortcut("find")).modalCollapsed).toBeUndefined();
    // A rejected open keeps the collapsed modal as it is.
    expect(surfaceReducer(collapsed, {type: "openModal", modal: {id: "createTable"}})).toBe(collapsed);
  });
});

describe("floating card", () => {
  it("Find shortcuts replace Go to and Fill Series but not other modals", () => {
    for (const id of ["goTo", "series"] as const) {
      expect(run({type: "openModal", modal: {id}}, surfaceOpens.findShortcut("find"))).toMatchObject({modal: undefined, card: {kind: "find", args: {mode: "find"}}});
    }
    expect(run({type: "openModal", modal: {id: "createTable"}}, surfaceOpens.findShortcut("replace")))
      .toMatchObject({modal: {id: "createTable"}, card: {kind: "find", args: {mode: "replace"}}});
  });

  it("Find buttons replace Go to only", () => {
    expect(run({type: "openModal", modal: {id: "goTo"}}, surfaceOpens.findButton("replace"))).toMatchObject({modal: undefined, card: {args: {mode: "replace"}}});
    expect(run({type: "openModal", modal: {id: "series"}}, surfaceOpens.findButton("find"))).toMatchObject({modal: {id: "series"}, card: {args: {mode: "find"}}});
  });

  it("switches mode and closes", () => {
    const state = run(surfaceOpens.findShortcut("find"), surfaceOpens.findShortcut("replace"));
    expect(state.card).toEqual({kind: "find", args: {mode: "replace"}});
    expect(surfaceReducer(state, {type: "closeCard"}).card).toBeUndefined();
    expect(surfaceReducer(initialSurfaceState, {type: "closeCard"})).toBe(initialSurfaceState);
  });
});

describe("finder, full-screen view and close top", () => {
  it("opens and closes the finder and print preview independently of a modal", () => {
    const state = run({type: "openModal", modal: {id: "goTo"}}, {type: "openFinder"}, {type: "openFullscreen", fullscreen: {kind: "print"}});
    expect(state).toMatchObject({finder: true, fullscreen: {kind: "print"}, modal: {id: "goTo"}});
    expect(surfaceReducer(state, {type: "closeFinder"}).finder).toBe(false);
    expect(surfaceReducer(state, {type: "closeFullscreen"}).fullscreen).toBeUndefined();
  });

  it("closes the topmost surface in order: finder, full screen, modal, card, panel", () => {
    let state = run(select({chartId: "chart-1"}), surfaceOpens.findShortcut("find"), {type: "openModal", modal: {id: "createTable"}},
      {type: "openFullscreen", fullscreen: {kind: "print"}}, {type: "openFinder"});
    const order: string[] = [];
    for (let step = 0; step < 6; step += 1) {
      const next = surfaceReducer(state, {type: "closeTop"});
      order.push(next.finder !== state.finder ? "finder" : next.fullscreen !== state.fullscreen ? "fullscreen" : next.modal !== state.modal ? "modal"
        : next.card !== state.card ? "card" : next.panel !== state.panel ? "panel" : "none");
      state = next;
    }
    expect(order).toEqual(["finder", "fullscreen", "modal", "card", "panel", "none"]);
  });

  it("applies the selection switch when close top closes conditional formatting", () => {
    expect(panelOf(run(select({pivotId: "pivot-1"}), {type: "openConditionalFormat", capture}, {type: "closeTop"}))).toEqual({kind: "pivotTable", targetId: "pivot-1"});
  });
});

describe("reset", () => {
  it("clears every slot and the remembered selection", () => {
    const state = run(select({chartId: "chart-1"}), surfaceOpens.findShortcut("find"), {type: "openModal", modal: {id: "createTable"}},
      {type: "openFullscreen", fullscreen: {kind: "print"}}, {type: "openFinder"});
    const reset = surfaceReducer(state, {type: "reset"});
    expect(reset).toEqual({finder: false, selection: {chartId: null, pivotId: null, slicerId: null}});
    // The same selection reported again by the new session opens its panel as on mount.
    expect(panelOf(surfaceReducer(reset, select({chartId: "chart-1"})))).toEqual({kind: "chart", targetId: "chart-1"});
  });
});

describe("workspace shortcut guard", () => {
  it("blocks while print preview or a guarded modal is open", () => {
    expect(blocksWorkspaceShortcuts(initialSurfaceState)).toBe(false);
    expect(blocksWorkspaceShortcuts(run({type: "openFullscreen", fullscreen: {kind: "print"}}))).toBe(true);
    const blocking: SurfaceModal[] = [{id: "protection", args: {mode: "sheet"}}, {id: "note", args: {mode: "edit"}}, {id: "hyperlink"},
      {id: "settings"}, {id: "colorTheme"}];
    expect(blocking.map(modal => blocksWorkspaceShortcuts(run({type: "openModal", modal})))).toEqual([true, true, true, true, true]);
    // A panel never blocks them: its own inputs keep their keys.
    expect(blocksWorkspaceShortcuts(run({type: "openDataValidation", targetId: "selection-1"}))).toBe(false);
    const open: SurfaceModal[] = [{id: "createTable"}, {id: "pasteSpecial"}, {id: "removeDuplicates"}, {id: "textToColumns"}, {id: "pivotCreation"},
      {id: "library"}, {id: "goTo"}, {id: "series"}, {id: "cellShift", args: {mode: "insert"}}];
    expect(open.map(modal => blocksWorkspaceShortcuts(run({type: "openModal", modal})))).toEqual([false, false, false, false, false, false, false, false, false]);
    expect(blocksWorkspaceShortcuts(run(surfaceOpens.findShortcut("find"), {type: "openFinder"}))).toBe(false);
  });
});

describe("dirty panel", () => {
  type Kind = "chart" | "pivotTable" | "slicer" | "conditionalFormat";
  const dirty = (kind: Kind, targetId?: string): SurfaceAction => ({type: "setPanelDirty", kind, targetId, dirty: true});
  const clean = (kind: Kind, targetId?: string): SurfaceAction => ({type: "setPanelDirty", kind, targetId, dirty: false});

  it("is never replaced by the selection: the switch waits and applies once the panel reports clean", () => {
    const held = run(select({chartId: "chart-1"}), dirty("chart", "chart-1"), select({chartId: "chart-2"}));
    expect(held.panel).toEqual({kind: "chart", targetId: "chart-1", collapsed: false, dirty: true,
      pendingExit: {next: {kind: "chart", targetId: "chart-2"}}});
    // The latest request wins.
    const later = surfaceReducer(held, select({chartId: "chart-2", pivotId: "pivot-1", slicerId: "slicer-1"}));
    expect(later.panel?.pendingExit).toEqual({next: {kind: "slicer", targetId: "slicer-1"}});
    expect(surfaceReducer(held, clean("chart", "chart-1")).panel).toEqual({kind: "chart", targetId: "chart-2", collapsed: false});
  });

  it("drops a pending switch when the panel's own target is requested again, staying dirty", () => {
    const held = run(select({chartId: "chart-1"}), dirty("chart", "chart-1"), {type: "openPivotFields", pivotId: "pivot-1"});
    expect(held.panel?.pendingExit).toEqual({next: {kind: "pivotTable", targetId: "pivot-1"}});
    const back = surfaceReducer(surfaceReducer(held, select({})), select({chartId: "chart-1"}));
    expect(back.panel).toEqual({kind: "chart", targetId: "chart-1", collapsed: false, dirty: true});
    expect(surfaceReducer(back, clean("chart", "chart-1")).panel).toEqual({kind: "chart", targetId: "chart-1", collapsed: false});
  });

  it("holds close and close-top back until clean; a lost target closes at once", () => {
    const open = run(select({chartId: "chart-1"}), dirty("chart", "chart-1"));
    const closes: SurfaceAction[] = [{type: "closePanel", kind: "chart"}, {type: "closePanel"}, {type: "closeTop"}];
    expect(closes.map(action => surfaceReducer(open, action).panel?.pendingExit)).toEqual([{}, {}, {}]);
    expect(closes.map(action => surfaceReducer(surfaceReducer(open, action), clean("chart", "chart-1")).panel)).toEqual([undefined, undefined, undefined]);
    expect(surfaceReducer(open, {type: "closePanel", kind: "chart", discard: true}).panel).toBeUndefined();
    expect(surfaceReducer(open, {type: "closePanel", kind: "slicer", discard: true})).toBe(open);
  });

  it("applies conditional formatting's close to the selection panel only once clean", () => {
    const held = run(select({pivotId: "pivot-1"}), {type: "openConditionalFormat", capture}, dirty("conditionalFormat"), {type: "closeTop"});
    expect(held.panel).toMatchObject({kind: "conditionalFormat", pendingExit: {next: {kind: "pivotTable", targetId: "pivot-1"}}});
    expect(panelOf(surfaceReducer(held, clean("conditionalFormat")))).toEqual({kind: "pivotTable", targetId: "pivot-1"});
  });

  it("ignores draft reports for another panel or target and repeated reports", () => {
    const open = run(select({chartId: "chart-1"}));
    expect(surfaceReducer(open, dirty("chart", "chart-2"))).toBe(open);
    expect(surfaceReducer(open, dirty("slicer", "chart-1"))).toBe(open);
    expect(surfaceReducer(open, clean("chart", "chart-1"))).toBe(open);
    const marked = surfaceReducer(open, dirty("chart", "chart-1"));
    expect(surfaceReducer(marked, dirty("chart", "chart-1"))).toBe(marked);
    expect(surfaceReducer(initialSurfaceState, dirty("chart", "chart-1"))).toBe(initialSurfaceState);
  });

  it("keeps the draft through collapse and clears everything on reset", () => {
    const held = run(select({chartId: "chart-1"}), dirty("chart", "chart-1"), {type: "setPanelCollapsed", collapsed: true}, select({chartId: "chart-2"}));
    expect(held.panel).toMatchObject({kind: "chart", targetId: "chart-1", collapsed: true, dirty: true});
    expect(surfaceReducer(held, {type: "reset"}).panel).toBeUndefined();
  });
});

describe("conditional formatting capture", () => {
  const other = {sheetId: "sheet-3", selection: {activeCell: {row: 4, col: 2}, ranges: [{start: {row: 4, col: 2}, end: {row: 4, col: 2}}]}};
  it("opens with the capture from the opening command, from either opener", () => {
    expect(run({type: "openConditionalFormat", capture}).panel?.capture).toEqual(capture);
    expect(run({type: "toggleConditionalFormat", capture}).panel?.capture).toEqual(capture);
  });

  it("keeps the open panel and its capture when it is opened again with another capture", () => {
    const open = run({type: "openConditionalFormat", capture});
    expect(surfaceReducer(open, {type: "openConditionalFormat", capture: other})).toBe(open);
    expect(surfaceReducer(open, {type: "toggleConditionalFormat", capture: other}).panel).toBeUndefined();
  });

  // Open CF on Sheet1 behind a dirty data validation draft, switch to Sheet3, then save or revert the draft (both report
  // the panel clean): CF opens on Sheet1, the capture its command took.
  it("opens behind a dirty draft with the capture from when its command ran", () => {
    const held = run({type: "openDataValidation", targetId: "selection-1"}, {type: "setPanelDirty", kind: "dataValidation", targetId: "selection-1", dirty: true},
      {type: "openConditionalFormat", capture});
    expect([held.panel?.kind, held.panel?.pendingExit?.next]).toEqual(["dataValidation", {kind: "conditionalFormat", capture}]);
    const clean = surfaceReducer(held, {type: "setPanelDirty", kind: "dataValidation", targetId: "selection-1", dirty: false});
    expect([clean.panel?.kind, clean.panel?.capture]).toEqual(["conditionalFormat", capture]);
  });
});
