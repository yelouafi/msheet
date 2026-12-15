import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookCommandCatalogReadModel} from "../workbook-command-catalog";

it("publishes history and browser operations without callbacks or clipboard permission assumptions", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const item = (id: string) => getWorkbookCommandCatalogReadModel(session.snapshot()).items.find(item => item.id === id)!;
  expect(item("undo").enabled).toBe(false);
  expect(item("redo").enabled).toBe(false);
  expect(item("paste")).toMatchObject({enabled: true, command: null, operation: {kind: "clipboard", mode: "paste"}});
  await session.pasteText("history");
  expect(item("undo")).toMatchObject({enabled: true, command: null, operation: {kind: "history", direction: "undo"}});
  await session.undo();
  expect(item("undo").enabled).toBe(false);
  expect(item("redo").enabled).toBe(true);
  await session.redo();
  session.beginEdit("draft");
  expect(item("undo").enabled).toBe(true);
  for (const id of ["copy", "cut", "paste"]) expect(item(id).enabled).toBe(false);
  session.dispose();
});

it("provides a validated hyperlink destination and guarded removal preserving cell text", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const item = (id: string) => getWorkbookCommandCatalogReadModel(session.snapshot()).items.find(item => item.id === id)!;
  expect(item("activate-hyperlink").enabled).toBe(false);
  expect(item("remove-hyperlink").enabled).toBe(false);
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Link"}]});
  await session.execute({kind: "cells.annotate", sheetId: "sheet-1", writes: [{row: 0, col: 0, hyperlink: {kind: "external", target: "https://example.com"}}]});
  expect(item("activate-hyperlink")).toMatchObject({enabled: true, operation: {kind: "openHyperlink", destination: {ok: true, kind: "external", url: "https://example.com"}}});
  const remove = item("remove-hyperlink").command!;
  session.selectCell("sheet-1", {row: 1, col: 0});
  expect(await session.execute(remove)).toMatchObject({status: "rejected", code: "notActiveCell"});
  session.selectCell("sheet-1", {row: 0, col: 0});
  expect((await session.execute(remove)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toMatchObject({input: "Link"});
  expect(item("activate-hyperlink").enabled).toBe(false);
  await session.undo();
  expect(item("activate-hyperlink").enabled).toBe(true);
  session.dispose();
});

it("enables paste variants from captured clipboard data and rechecks authority at execution", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const variants = () => getWorkbookCommandCatalogReadModel(session.snapshot()).items.filter(item => item.id.startsWith("paste-special-"));
  expect(variants().map(item => item.id)).toEqual([
    "paste-special-values", "paste-special-formula", "paste-special-formats", "paste-special-validation", "paste-special-column-width",
  ]);
  expect(variants().every(item => !item.enabled)).toBe(true);
  await session.pasteText("=1+2");
  session.copySelection();
  const captured = variants();
  expect(captured).toHaveLength(5);
  expect(captured.every(item => item.enabled)).toBe(true);
  session.selectCell("sheet-1", {row: 2, col: 2});
  expect((await session.execute(captured[0].command!)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 2, col: 2})?.input).toBe("3");
  await session.undo();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 2, col: 2})?.input).toBeUndefined();
  session.beginEdit("draft");
  expect(variants().every(item => !item.enabled)).toBe(true);
  expect(await session.execute(captured[0].command!)).toMatchObject({status: "rejected", code: "editingUnavailable"});
  session.clearClipboard();
  expect(captured).toHaveLength(5);
  expect(captured.every(item => item.enabled)).toBe(true);
  session.dispose();
});

it("publishes unique plain command identities and dispatches formatting without browser labels", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const captured = session.snapshot(), catalog = getWorkbookCommandCatalogReadModel(captured);
  expect(new Set(catalog.items.map(item => item.id)).size).toBe(catalog.items.length);
  expect(catalog.items.map(item => item.id)).toEqual(expect.arrayContaining([
    "format-bold", "align-left", "align-top", "wrap-wrap", "format-font-size-18", "format-number-automatic",
    "fill-down", "merge-all", "view-freeze-top-row", "view-gridlines", "clear-formatting", "trim-whitespace", "set-print-area-from-selection",
  ]));
  expect(Object.isFrozen(catalog.items)).toBe(true);
  expect(JSON.parse(JSON.stringify(catalog))).toEqual(catalog);
  expect((await session.execute(catalog.items.find(item => item.id === "format-bold")!.command!)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.bold).toBe(true);
  expect((await session.execute(catalog.items.find(item => item.id === "format-font-size-18")!.command!)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.fontSize).toBe(18);
  expect(getWorkbookCommandCatalogReadModel(captured)).toEqual(catalog);
  session.beginEdit("draft");
  expect(getWorkbookCommandCatalogReadModel(session.snapshot()).items.filter(item => item.operation?.kind !== "history")).toHaveLength(104);
  expect(getWorkbookCommandCatalogReadModel(session.snapshot()).items.filter(item => item.operation?.kind !== "history").every(item => !item.enabled)).toBe(true);
  session.dispose();
});

it("retains merge confirmation as a separate descriptor and updates the primary identity after merging", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Keep"}, {row: 0, col: 1, input: "Covered"}]});
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}]});
  const item = getWorkbookCommandCatalogReadModel(session.snapshot()).items.find(item => item.id === "merge-all")!;
  expect(item.enabled).toBe(true); expect(item.confirmationCommand?.kind).toBe("session.confirmMerge");
  expect((await session.execute(item.command!)).status).toBe("rejected");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("Covered");
  expect((await session.execute(item.confirmationCommand!)).status).toBe("committed");
  expect(getWorkbookCommandCatalogReadModel(session.snapshot()).items.find(item => item.id === "split-cells")?.enabled).toBe(true);
  await session.undo(); expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("Covered");
  session.dispose();
});

it("captures print selections and clears an explicit number format through Automatic", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  session.select("sheet-1", {activeCell: {row: 2, col: 2}, ranges: [{start: {row: 2, col: 2}, end: {row: 4, col: 4}}]});
  const print = getWorkbookCommandCatalogReadModel(session.snapshot()).items.find(item => item.id === "set-print-area-from-selection")!;
  await session.selectCell("sheet-1", {row: 0, col: 0});
  expect(await session.execute(print.command!)).toMatchObject({status: "rejected", code: "selectionChanged"});
  session.select("sheet-1", {activeCell: {row: 2, col: 2}, ranges: [{start: {row: 2, col: 2}, end: {row: 4, col: 4}}]});
  expect((await session.execute(print.command!)).status).toBe("committed");
  await session.selectCell("sheet-1", {row: 0, col: 0});
  expect(session.snapshot().workbook.sheet("sheet-1").printSettings?.printArea).toEqual([{start: {row: 2, col: 2}, end: {row: 4, col: 4}}]);
  await session.execute({kind: "session.formatSelection", format: {displayFormat: "0.00"}});
  const automatic = getWorkbookCommandCatalogReadModel(session.snapshot()).items.find(item => item.id === "format-number-automatic")!;
  expect((await session.execute(automatic.command!)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.displayFormat).toBeUndefined();
  session.dispose();
});

it("exposes asynchronous cell-shift preparation and executes structural descriptors", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Keep"}]});
  const before = getWorkbookCommandCatalogReadModel(session.snapshot());
  expect(before.preparation.cellShifts).toMatchObject({status: "unchecked", canCheck: true});
  expect(before.items.find(item => item.id === "insert-cells-shift-down")?.enabled).toBe(false);
  await session.requestCellShiftAvailability();
  const ready = getWorkbookCommandCatalogReadModel(session.snapshot());
  expect(ready.preparation.cellShifts.status).toBe("ready");
  const shift = ready.items.find(item => item.id === "insert-cells-shift-down")!;
  expect(shift.enabled).toBe(true); expect((await session.execute(shift.command!)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.input).toBe("Keep");
  await session.undo();
  const insert = getWorkbookCommandCatalogReadModel(session.snapshot()).items.find(item => item.id === "insert-rows-above")!;
  expect(insert.enabled).toBe(true); expect((await session.execute(insert.command!)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.input).toBe("Keep");
  session.dispose();
});

it.each([["row", "rows", "hiddenRows", "rowGroups"], ["column", "columns", "hiddenColumns", "columnGroups"]] as const)(
  "publishes hide, unhide, group and ungroup for selected %s as undoable descriptors", async (axis, noun, hiddenField, groupField) => {
    const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
    const item = (id: string) => getWorkbookCommandCatalogReadModel(session.snapshot()).items.find(item => item.id === id)!;
    await session.selectHeader("sheet-1", {kind: axis, index: 1}); await session.selectHeader("sheet-1", {kind: axis, index: 2}, true);
    expect(item(`hide-${noun}`)).toMatchObject({category: "format", enabled: true});
    expect(item(`show-${noun}`).enabled).toBe(false);
    expect(item(`group-${noun}`)).toMatchObject({category: "data", enabled: true});
    expect(item(`ungroup-${noun}`).enabled).toBe(false);
    expect((await session.execute(item(`hide-${noun}`).command!)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1")[hiddenField]).toEqual({1: true, 2: true});
    await session.undo();
    expect(session.snapshot().workbook.sheet("sheet-1")[hiddenField]).toEqual({});
    expect((await session.execute(item(`group-${noun}`).command!)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1")[groupField]).toMatchObject([{start: 1, end: 2, collapsed: false}]);
    expect(item(`ungroup-${noun}`).enabled).toBe(true);
    expect((await session.execute(item(`ungroup-${noun}`).command!)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1")[groupField]).toEqual([]);
    session.beginEdit("draft");
    for (const id of [`hide-${noun}`, `show-${noun}`, `group-${noun}`, `ungroup-${noun}`]) expect(item(id).enabled).toBe(false);
    session.dispose();
  });

it("carries each fill direction's disabled reason, and none for an enabled direction", () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    const fill = () => getWorkbookCommandCatalogReadModel(session.snapshot()).items.filter(item => item.id.startsWith("fill-") && item.id !== "fill-series")
      .map(({id, enabled, disabledReason}) => [id, enabled, disabledReason]);
    expect(fill()).toEqual([["fill-down", false, "singleCell"], ["fill-up", false, "singleCell"], ["fill-left", false, "singleCell"], ["fill-right", false, "singleCell"]]);
    session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 0}}]});
    expect(fill()).toEqual([["fill-down", true, undefined], ["fill-up", true, undefined], ["fill-left", false, "singleColumn"], ["fill-right", false, "singleColumn"]]);
  } finally {session.dispose();}
});
