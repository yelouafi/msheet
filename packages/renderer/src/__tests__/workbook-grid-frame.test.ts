import { expect, it } from "vitest";
import { createWorkbookSession, getWorkbookPrintReadModel } from "@msheet/session";
import { createWorkbookGridFrame } from "../workbook-grid-frame";
import { createSpreadsheetPrintPreviewViewModel } from "../print-preview-view-model";
const sheetId = "sheet-1", viewport = {width: 600, height: 300, scrollLeft: 0, scrollTop: 0};

it("reuses painted cells when returning to a zoom with unchanged content, and invalidates dimensions and provenance", async () => {
  const session = createWorkbookSession({rows: 4, cols: 3}, error => {throw error;});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "42"}]});
    await session.execute({kind: "sheet.setZoom", sheetId, zoom: 110});
    const first = createWorkbookGridFrame(session.snapshot(), viewport);
    expect(first.frame.cellPanes).toHaveLength(1);
    expect(first.frame.cellPanes[0].cells).toHaveLength(12);
    expect(first.frame.cellPanes[0].cells[0]).toMatchObject({displayValue: "42", rect: {width: 110.00000000000001, height: 26.400000000000002}});
    await session.execute({kind: "sheet.setZoom", sheetId, zoom: 100});
    const normal = createWorkbookGridFrame(session.snapshot(), viewport);
    expect(normal.frame.cellPanes[0].cells[0]).toMatchObject({displayValue: "42", rect: {width: 100, height: 24}});
    await session.execute({kind: "sheet.setZoom", sheetId, zoom: 110});
    const returned = createWorkbookGridFrame(session.snapshot(), viewport);
    expect(returned.frame.cellPanes).toHaveLength(1);
    expect(returned.frame.cellPanes[0].cells).toHaveLength(12);
    expect(returned.frame.cellPanes[0].cells[0]).toBe(first.frame.cellPanes[0].cells[0]);
    expect(returned.foregroundCacheKey).toBe(first.foregroundCacheKey);
    expect(returned.frame.layout).toBe(first.frame.layout);
    let baseSize: number | null = null;
    session.attachRowHeightResolver(() => ({updates: [{sheetId, writes: [{index: 0, size: 52}]}],
      automaticRows: [{sheetId, row: 0, baseSize, size: 52}]}));
    expect((await session.refreshRowHeights().result).status).toBe("committed");
    const measured = createWorkbookGridFrame(session.snapshot(), viewport);
    expect(measured.foregroundCacheKey).not.toBe(returned.foregroundCacheKey);
    expect(measured.frame.cellPanes[0].cells).toHaveLength(12);
    expect(measured.frame.cellPanes[0].cells[0]).toMatchObject({displayValue: "42", rect: {width: 110.00000000000001, height: 57.2}});
    baseSize = 24;
    expect((await session.refreshRowHeights().result).status).toBe("committed");
    const refreshed = createWorkbookGridFrame(session.snapshot(), viewport);
    expect(refreshed.foregroundCacheKey).not.toBe(measured.foregroundCacheKey);
    expect(refreshed.frame.cellPanes[0].cells).toHaveLength(12);
    expect(refreshed.frame.cellPanes[0].cells).toEqual(measured.frame.cellPanes[0].cells);
    expect(session.snapshot().workbook.document().results.automaticRows).toEqual([{sheetId: "sheet-1", row: 0, baseSize: 24, size: 52}]);
    expect(first.frame.cellPanes[0].cells[0].rect.height).toBe(26.400000000000002);
  } finally {session.dispose();}
});

it("keeps only the four most recently used zoom layouts and painted scopes per content version", async () => {
  const session = createWorkbookSession({rows: 4, cols: 3}, error => {throw error;});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "42"}]});
    const frameAt = async (zoom: number) => {
      await session.execute({kind: "sheet.setZoom", sheetId, zoom});
      return createWorkbookGridFrame(session.snapshot(), viewport);
    };
    const at110 = await frameAt(110), at120 = await frameAt(120);
    await frameAt(130); await frameAt(140);
    // Touch 110 so 120 becomes the least recently used, then add a fifth zoom.
    expect((await frameAt(110)).frame.layout).toBe(at110.frame.layout);
    await frameAt(150);
    const again110 = await frameAt(110), again120 = await frameAt(120);
    expect(again110.frame.layout).toBe(at110.frame.layout);
    expect(again110.frame.cellPanes[0].cells[0]).toBe(at110.frame.cellPanes[0].cells[0]);
    expect(again120.frame.layout).not.toBe(at120.frame.layout);
    expect(again120.frame.cellPanes[0].cells[0]).not.toBe(at120.frame.cellPanes[0].cells[0]);
    expect(again120.frame.cellPanes[0].cells[0]).toEqual(at120.frame.cellPanes[0].cells[0]);
  } finally {session.dispose();}
});

it("keeps exact number-format whitespace in grid and print cells through history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5, settings: {locale: 'en-US'}}, () => {});
  try {
    await session.pasteText('-296.49\n1347.56\n0');
    await session.formatSelection({displayFormat: '#,##0.00_ ;[Red]\\-#,##0.00\\ '});
    const display = () => {
      const snapshot = session.snapshot();
      const gridCells = createWorkbookGridFrame(snapshot, viewport).frame.cellPanes.flatMap(pane => pane.cells)
        .filter(cell => cell.bounds.topLeft.col === 0 && cell.bounds.topLeft.row < 3);
      const grid = gridCells.map(cell => cell.displayValue);
      const print = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(snapshot), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
      expect(print.pages).toHaveLength(1);
      expect(print.pages[0].cells.map(cell => cell.text)).toEqual(grid);
      expect(gridCells[0].textColor).toBe('#ff0000');
      return grid;
    };
    expect(display()).toEqual(['-296.49 ', '1,347.56 ', '0.00 ']);
    await session.formatSelection({displayFormat: '0.00'});
    await session.undo();
    expect(display()).toEqual(['-296.49 ', '1,347.56 ', '0.00 ']);
    await session.redo();
    expect(createWorkbookGridFrame(session.snapshot(), viewport).frame.cellPanes[0].cells[0].displayValue).toBe('-296.49');
  } finally {session.dispose();}
});
it("reuses foreground content across selection and invalidates editing, display, layout and revisions", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.pasteText("=1+2");
    const first = createWorkbookGridFrame(session.snapshot(), viewport);
    await session.selectCell(sheetId, {row: 1, col: 1});
    const selected = createWorkbookGridFrame(session.snapshot(), viewport);
    expect(selected.foregroundCacheKey).toBe(first.foregroundCacheKey);
    expect(selected.frame.cellPanes[0].cells[0]).toBe(first.frame.cellPanes[0].cells[0]);
    session.beginEdit();
    expect(createWorkbookGridFrame(session.snapshot(), viewport).foregroundCacheKey).not.toBe(first.foregroundCacheKey);
    session.cancelEdit();
    expect(createWorkbookGridFrame(session.snapshot(), viewport).foregroundCacheKey).toBe(first.foregroundCacheKey);
    expect(createWorkbookGridFrame(session.snapshot(), viewport, {showFormulas: true}).foregroundCacheKey).not.toBe(first.foregroundCacheKey);
    await session.execute({kind: "sheet.setZoom", sheetId, zoom: 200});
    expect(createWorkbookGridFrame(session.snapshot(), viewport).foregroundCacheKey).not.toBe(first.foregroundCacheKey);
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=4+5"}]});
    const edited = createWorkbookGridFrame(session.snapshot(), viewport);
    expect(edited.foregroundCacheKey).not.toBe(first.foregroundCacheKey);
    expect(edited.frame.cellPanes[0].cells[0].displayValue).toBe("9");
    expect(first.frame.cellPanes[0].cells[0].displayValue).toBe("3");
  } finally {session.dispose();}
});
it("renders split chart drafts as separate dashed outlines and suppresses the selection overlay", async () => {
  const session = createWorkbookSession({rows: 30, cols: 10}, () => {});
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {}}});
  session.setChartReference({objectId: "object-1", draft: {sheetId, text: "A1:B1,A3:B3", target: {kind: "source"}}});
  const frame = createWorkbookGridFrame(session.snapshot(), viewport).frame;
  expect(frame.overlayCommandGroups[3]).toEqual([]);
  const lines = frame.overlayCommandGroups.flat().filter(item => item.command.kind === "line" && item.command.color === "#1a73e8");
  expect(lines.length).toBeGreaterThan(0);
  expect(lines.every(item => item.command.kind === "line" && item.command.lineStyle === "dashed")).toBe(true);
  const vertical = lines.filter(item => item.command.kind === "line" && item.command.axis === "vertical");
  expect(vertical).toHaveLength(4);
  expect(vertical.every(item => item.command.kind === "line" && item.command.rect.height <= 25)).toBe(true);
  session.setChartReference(null);
  expect(createWorkbookGridFrame(session.snapshot(), viewport).frame.overlayCommandGroups[3].length).toBeGreaterThan(0);
  session.dispose();
});
it("outlines selected clipboard regions without shading the gaps", async () => {
  const session = createWorkbookSession({rows: 30, cols: 10}, () => {});
  session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, {start: {row: 2, col: 0}, end: {row: 2, col: 1}},
  ]});
  expect(session.copySelection().status).toBe("copied");
  const commands = createWorkbookGridFrame(session.snapshot(), viewport).frame.overlayCommandGroups[1];
  expect(commands.some(item => item.command.kind === "text")).toBe(false);
  const fills = commands.filter(item => item.command.kind === "fillRect" && item.command.color === "rgba(26, 115, 232, 0.04)");
  expect(fills.map(item => item.command.rect)).toEqual([
    {left: 0, top: 0, width: 200, height: 24}, {left: 0, top: 48, width: 200, height: 24},
  ]);
  session.dispose();
});
it("retains copied-range geometry across navigation and clears it with clipboard state", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  await session.pasteText("A\tB\tC\nD\tE\tF\nG\tH\tI");
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
  expect(session.copySelection().status).toBe("copied");
  const captured = session.snapshot(), scrolled = {...viewport, scrollLeft: 30, scrollTop: 10};
  const commands = createWorkbookGridFrame(captured, scrolled).frame.overlayCommandGroups[1];
  const lines = commands.filter(item => item.command.kind === "line");
  expect(lines.length).toBeGreaterThan(0);
  expect(lines.every(item => item.command.kind === "line" && item.command.lineStyle === "dashed")).toBe(true);
  expect(lines.some(item => item.stickyX)).toBe(true);
  expect(lines.some(item => item.stickyY)).toBe(true);
  await session.selectCell(sheetId, {row: 10, col: 10});
  expect(createWorkbookGridFrame(session.snapshot(), scrolled).frame.overlayCommandGroups[1]).toEqual(commands);
  session.clearClipboard();
  expect(createWorkbookGridFrame(session.snapshot(), scrolled).frame.overlayCommandGroups[1]).toEqual([]);
  expect(createWorkbookGridFrame(captured, scrolled).frame.overlayCommandGroups[1]).toEqual(commands);
  expect(createWorkbookGridFrame({...captured, clipboard: {...captured.clipboard!, sheetId: "other"}}, scrolled)
    .frame.overlayCommandGroups[1]).toEqual([]);
  session.dispose();
});
it.each([{rows: 100, cols: 30}, {rows: 100, cols: 2}, {rows: 2, cols: 30}, {rows: 2, cols: 2}])(
  "reserves only visible scrollbar tracks when clipping overlays ($rows rows, $cols columns)", async dimensions => {
  const session = createWorkbookSession(dimensions, () => {});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject",
  }});
  const output = createWorkbookGridFrame(session.snapshot(), viewport);
  const surface = output.frame.renderTransaction.sheetSurfaceRect;
  const right = output.scrollbarModel.vertical?.track.left ?? surface.left + surface.width;
  const bottom = output.scrollbarModel.horizontal?.track.top ?? surface.top + surface.height;
  expect(output.checkboxes[0].paneRect).toEqual({left: 0, top: 0, width: right - surface.left, height: bottom - surface.top});
  session.beginEdit("draft");
  const editor = createWorkbookGridFrame(session.snapshot(), viewport).editor!;
  expect(editor.clipRect).toEqual(output.checkboxes[0].paneRect);
  const {createMeasuredGridCellEditorViewModel} = await import("../measured-cell-editor-view-model");
  const measured = createMeasuredGridCellEditorViewModel(editor, {width: 1000, height: 1000});
  expect(measured.clipPath).not.toBeUndefined();
  expect(measured.visible).toBe(true);
  session.dispose();
});
it("places the replacement editor using captured merged-cell geometry and formatting", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, mode: "all", coveredContent: "reject"});
  await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {textColor: "#cc0000", align: "right"}}]});
  expect(createWorkbookGridFrame(session.snapshot(), viewport).editor).toBeNull();
  session.beginEdit("=C3");
  const before = session.snapshot(), output = createWorkbookGridFrame(before, viewport), editor = output.editor!;
  expect(editor.cellWidth).toBe(output.frame.layout.columnBoundaries[2]);
  expect(editor.textColor).toBe("#cc0000");
  expect(editor.editorTextStyle.textAlign).toBe("right");
  expect(editor.formulaAssist.refTextSegments.map(segment => segment.text).join("")).toBe("=C3");
  session.setEditInput("new draft");
  expect(createWorkbookGridFrame(before, viewport).editor).toEqual(editor);
  session.dispose();
});
it("paints only active-sheet draft references and retains captured highlights", () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  session.beginEdit("=B2:C3+Other!D4");
  const before = session.snapshot(), commands = createWorkbookGridFrame(before, viewport).frame.overlayCommandGroups[0];
  expect(commands).toHaveLength(4);
  expect(commands.every(item => item.command.color === "#4285f4")).toBe(true);
  session.setEditInput("=D4");
  expect(createWorkbookGridFrame(session.snapshot(), viewport).frame.overlayCommandGroups[0]).not.toEqual(commands);
  expect(createWorkbookGridFrame(before, viewport).frame.overlayCommandGroups[0]).toEqual(commands);
  session.setEditInput("plain");
  expect(createWorkbookGridFrame(session.snapshot(), viewport).frame.overlayCommandGroups[0]).toEqual([]);
  session.dispose();
});
it("assembles panes, selections and executable overlays from the same captured session", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "TRUE"}]});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {kind: "boolean"}, invalidBehavior: "reject", allowBlank: true,
  }});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});
  const snapshot = session.snapshot(), viewportFacts = {...viewport}, output = createWorkbookGridFrame(snapshot, viewportFacts);
  viewportFacts.scrollTop = 1000;
  expect(output.frame.renderTransaction.viewport.scrollTop).toBe(0);
  expect(output.frame.cellPanes).toHaveLength(4);
  expect(output.frame.cellPanes.find(pane => pane.pane.id === "corner")?.cells[0].checkbox?.state).toBe("checked");
  expect(output.checkboxes).toHaveLength(1);
  expect(output.frame.overlayCommandGroups[3].length).toBeGreaterThan(0);
  session.beginEdit();
  const editing = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(editing.frame.layout).toBe(output.frame.layout);
  expect(editing.checkboxes).toEqual([]);
  expect(editing.frame.overlayCommandGroups[3]).toEqual([]);
  expect(createWorkbookGridFrame(snapshot, viewport).checkboxes).toEqual(output.checkboxes);
  expect((await session.execute(output.checkboxes[0].readModel.toggleCommand)).status).toBe("committed");
  session.dispose();
});
it("reuses sealed layout across selection changes and invalidates it for geometry or zoom", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const before = createWorkbookGridFrame(session.snapshot(), viewport);
  session.navigate("down");
  const selected = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(selected.frame.layout).toBe(before.frame.layout);
  expect(selected.frame.headerSelection.ranges).not.toEqual(before.frame.headerSelection.ranges);
  expect(Object.isFrozen(selected.frame.layout.columnBoundaries)).toBe(true);
  await session.execute({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: 140}]});
  const resized = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(resized.frame.layout).not.toBe(before.frame.layout);
  expect(resized.frame.layout.columnBoundaries[1]).toBe(140);
  await session.execute({kind: "sheet.setZoom", sheetId, zoom: 200});
  expect(createWorkbookGridFrame(session.snapshot(), viewport).frame.layout.columnBoundaries[1]).toBe(280);
  session.dispose();
});

it("hits only sheet-body cells with frozen panes and scrolled geometry", async () => {
  const {hitTestWorkbookGridCell} = await import("../workbook-grid-frame");
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});
  const output = createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 200, scrollTop: 240});
  const rect = output.frame.renderTransaction.sheetSurfaceRect;
  expect(hitTestWorkbookGridCell(output, {x: rect.left + 5, y: rect.top + 5})).toEqual({row: 0, col: 0});
  const body = hitTestWorkbookGridCell(output, {x: rect.left + 150, y: rect.top + 100});
  expect(body!.row).toBeGreaterThan(1); expect(body!.col).toBeGreaterThan(1);
  for (const point of [{x: rect.left - 1, y: rect.top + 5}, {x: rect.left + 5, y: rect.top - 1},
    {x: rect.left + rect.width, y: rect.top + 5}, {x: NaN, y: rect.top + 5}])
    expect(hitTestWorkbookGridCell(output, point)).toBeNull();
  session.dispose();
});

it("clips a scrolled body editor to its pane while retaining its draft model", async () => {
  const {createMeasuredGridCellEditorViewModel} = await import("../measured-cell-editor-view-model");
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});
  await session.selectCell(sheetId, {row: 1, col: 1}); session.beginEdit("body draft");
  const output = createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 50, scrollTop: 12});
  const editor = output.editor!, measured = createMeasuredGridCellEditorViewModel(editor, {width: 150, height: 30});
  expect(editor.clipRect).toMatchObject({left: 100, top: 24});
  expect(measured.clipPath).toBe("inset(12px 0px 0px 50px)");
  expect(measured.visible).toBe(true);
  const far = createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 500, scrollTop: 500});
  expect(far.editor).not.toBeNull();
  expect(createMeasuredGridCellEditorViewModel(far.editor!, {width: 150, height: 30})).toMatchObject({visible: false, clipPath: "inset(100%)"});
  expect(session.snapshot().editing?.input).toBe("body draft"); session.dispose();
});

it("resolves frozen and scrolled header selection targets", async () => {
  const {hitTestWorkbookGridHeader} = await import("../workbook-grid-frame");
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});
  const output = createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 200, scrollTop: 240});
  expect(hitTestWorkbookGridHeader(output, {x: 20, y: 10})).toEqual({kind: "all"});
  expect(hitTestWorkbookGridHeader(output, {x: 100, y: 10})).toEqual({kind: "column", index: 0});
  expect(hitTestWorkbookGridHeader(output, {x: 200, y: 10})).toEqual({kind: "column", index: 3});
  expect(hitTestWorkbookGridHeader(output, {x: 20, y: 36})).toEqual({kind: "row", index: 0});
  expect(hitTestWorkbookGridHeader(output, {x: 20, y: 60})).toEqual({kind: "row", index: 11});
  expect(hitTestWorkbookGridHeader(output, {x: 590, y: 20})).toBeNull(); session.dispose();
});

it("renders captured panel references through frozen panes only on their owning worksheet", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});
  session.setConditionalFormatReference({target: "applyRange", sheetId, cell: {row: 0, col: 0},
    ranges: [{start: {row: 0, col: 0}, end: {row: 4, col: 3}}]});
  const captured = session.snapshot(), scrolled = {...viewport, scrollLeft: 30, scrollTop: 10};
  const references = createWorkbookGridFrame(captured, scrolled).frame.overlayCommandGroups[0];
  expect(references.length).toBeGreaterThan(0);
  expect(references.some(command => command.stickyX)).toBe(true);
  expect(references.some(command => command.stickyY)).toBe(true);
  await session.createSheet("Other");
  expect(createWorkbookGridFrame(session.snapshot(), scrolled).frame.overlayCommandGroups[0]).toEqual([]);
  session.setConditionalFormatReference(null);
  expect(createWorkbookGridFrame(captured, scrolled).frame.overlayCommandGroups[0]).toEqual(references);
  session.dispose();
});

it("presents an armed painter without competing fill/resize handles or a clipboard outline", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("TRUE\nFALSE");
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}],
    condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "warn"}});
  expect(createWorkbookGridFrame(session.snapshot(), viewport).checkboxes.length).toBeGreaterThan(0);
  session.copySelection(); session.captureFormatPainter();
  const frame = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(frame.selectionCursor).toBe("crosshair"); expect(frame.canResize).toBe(false);
  expect(frame.autofill).toBeNull(); expect(frame.tableResize).toBeNull();
  expect(frame.checkboxes).toEqual([]); expect(frame.tableFilters).toEqual([]);
  expect(frame.validationControl).toBeNull(); expect(frame.tableTotal).toBeNull();
  expect(frame.frame.overlayCommandGroups[1]).toEqual([]);
  session.cancelFormatPainter();
  expect(createWorkbookGridFrame(session.snapshot(), viewport).selectionCursor).toBeUndefined(); session.dispose();
});
