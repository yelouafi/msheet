import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookToolbarFormattingReadModel} from "../workbook-toolbar-formatting";
import {getWorkbookCommandCatalogReadModel} from "../workbook-command-catalog";
import {getWorkbookCellReadModel, getWorkbookCellReadModels} from "../workbook-cell-read-model";
import {getCellDisplayTextAlign} from "../cell-display";

it("publishes centre-across separately from plain-centred display and leaves the three alignment commands inactive", async () => {
  const session = createWorkbookSession({rows: 3, cols: 3}, error => {throw error;});
  try {
    await session.pasteText("Title\t\t9");
    await session.selectCell("sheet-1", {row: 0, col: 0});
    expect((await session.formatSelection({align: "centerAcrossSelection"})).status).toBe("committed");
    const snapshot = session.snapshot();
    const cells = getWorkbookCellReadModels(snapshot, {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 2}});
    expect(cells).toHaveLength(3);
    expect(cells.map(cell => [cell.textAlign, cell.centerAcrossSelection])).toEqual([["center", true], ["left", false], ["right", false]]);
    expect(getCellDisplayTextAlign({input: "", value: null, format: {align: "centerAcrossSelection"}})).toBe("center");
    expect(getWorkbookToolbarFormattingReadModel(snapshot).horizontalAligns.map(item => [item.align, item.active, item.enabled]))
      .toEqual([["left", false, true], ["center", false, true], ["right", false, true]]);
    expect(getWorkbookCommandCatalogReadModel(snapshot).items.filter(item => /^align-(left|center|right|centerAcrossSelection)$/.test(item.id))
      .map(item => [item.id, item.active, item.enabled])).toEqual([["align-left", false, true], ["align-center", false, true], ["align-right", false, true]]);
    for (const align of ["left", "center", "right"] as const) {
      const item = getWorkbookToolbarFormattingReadModel(session.snapshot()).horizontalAligns.find(item => item.align === align)!;
      expect((await session.execute(item.command)).status).toBe("committed");
      expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.align).toBe(align);
      expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).horizontalAligns.map(item => item.active))
        .toEqual(align === "left" ? [true, false, false] : align === "center" ? [false, true, false] : [false, false, true]);
      await session.undo();
      expect(session.snapshot().workbook.document()).toEqual(snapshot.workbook.document());
    }
  } finally {session.dispose();}
});

it.each(["internal", "portable"] as const)("keeps centre-across and ordinary centre distinct through %s clipboard paste", async mode => {
  const session = createWorkbookSession({rows: 4, cols: 3}, error => {throw error;});
  try {
    await session.pasteText("Title\tCentre");
    expect((await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, format: {align: "centerAcrossSelection"}}, {row: 0, col: 1, format: {align: "center"}},
    ]})).status).toBe("committed");
    session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}]});
    expect(session.copySelection()).toMatchObject({status: "copied", text: "Title\tCentre"});
    const portable = JSON.parse(JSON.stringify(session.exportClipboardDocuments()));
    await session.selectCell("sheet-1", {row: 2, col: 0});
    expect((await (mode === "internal" ? session.pasteClipboard() : session.pasteClipboardDocuments(portable))).status).toBe("committed");
    expect(getWorkbookCellReadModels(session.snapshot(), {topLeft: {row: 2, col: 0}, bottomRight: {row: 2, col: 1}})
      .map(cell => [cell.display.text, cell.cell?.format?.align])).toEqual([["Title", "centerAcrossSelection"], ["Centre", "center"]]);
  } finally {session.dispose();}
});

it.each(["left", "center", "right"] as const)("uses effective %s CF alignment in single and batch reads, restoring centre-across through undo/redo", async align => {
  const session = createWorkbookSession({rows: 3, cols: 3}, error => {throw error;});
  const coord = {row: 0, col: 0}, bounds = {topLeft: coord, bottomRight: coord};
  const readAlignment = () => {
    const snapshot = session.snapshot();
    expect(snapshot.workbook.cell("sheet-1", coord)?.format?.align).toBe("centerAcrossSelection");
    expect(snapshot.workbook.sheet("sheet-1").conditionalFormats).toHaveLength(1);
    const single = getWorkbookCellReadModel(snapshot, coord), batch = getWorkbookCellReadModels(snapshot, bounds);
    expect(batch).toHaveLength(1);
    return [[single.textAlign, single.centerAcrossSelection], [batch[0].textAlign, batch[0].centerAcrossSelection]];
  };
  try {
    await session.pasteText("9");
    expect((await session.formatSelection({align: "centerAcrossSelection"})).status).toBe("committed");
    expect((await session.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
      ranges: [{start: coord, end: coord}], condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {align},
    }})).status).toBe("committed");
    const matching = session.snapshot().workbook.document();
    expect(readAlignment()).toEqual([[align, false], [align, false]]);
    expect((await session.pasteText("1")).status).toBe("committed");
    const nonmatching = session.snapshot().workbook.document();
    expect(readAlignment()).toEqual([["center", true], ["center", true]]);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(matching);
    expect(readAlignment()).toEqual([[align, false], [align, false]]);
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(nonmatching);
    expect(readAlignment()).toEqual([["center", true], ["center", true]]);
  } finally {session.dispose();}
});


it.each(["left", "center", "right"] as const)("publishes effective %s on an empty follower outside the window batch", async align => {
  const session = createWorkbookSession({rows: 2, cols: 5}, error => {throw error;});
  const owner = {row: 0, col: 0}, follower = {row: 0, col: 2};
  try {
    expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...owner, input: "Title"}]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [owner, {row: 0, col: 1}, follower, {row: 0, col: 3}]
      .map(coord => ({...coord, format: {align: "centerAcrossSelection"}}))})).status).toBe("committed");
    const before = session.snapshot();
    expect((await session.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
      ranges: [{start: follower, end: follower}], condition: {type: "formula", formula: "=TRUE"}, format: {align},
    }})).status).toBe("committed");
    const snapshot = session.snapshot();
    expect(snapshot.workbook.sheet("sheet-1").conditionalFormats).toHaveLength(1);
    const batch = getWorkbookCellReadModels(snapshot, {topLeft: owner, bottomRight: {row: 0, col: 1}});
    expect(batch).toHaveLength(2);
    expect(batch.map(cell => [cell.hasContent, cell.centerAcrossSelection])).toEqual([[true, true], [false, true]]);
    expect(getWorkbookCellReadModel(snapshot, follower)).toMatchObject({hasContent: false, textAlign: align, centerAcrossSelection: false});
    expect(getWorkbookCellReadModel(before, follower)).toMatchObject({hasContent: false, textAlign: "center", centerAcrossSelection: true});
    await session.undo();
    expect(getWorkbookCellReadModel(session.snapshot(), follower)).toMatchObject({hasContent: false, centerAcrossSelection: true});
    await session.redo();
    expect(getWorkbookCellReadModel(session.snapshot(), follower)).toMatchObject({hasContent: false, centerAcrossSelection: false});
  } finally {session.dispose();}
});

it("publishes spill growth and shrinkage into an empty centre-across follower", async () => {
  const session = createWorkbookSession({rows: 3, cols: 5}, error => {throw error;});
  const follower = {row: 1, col: 1};
  try {
    expect((await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{...follower, format: {align: "centerAcrossSelection"}}]})).status).toBe("committed");
    const read = () => {
      const snapshot = session.snapshot(), batch = getWorkbookCellReadModels(snapshot, {topLeft: follower, bottomRight: follower});
      expect(batch).toHaveLength(1);
      expect(batch[0]).toEqual(getWorkbookCellReadModel(snapshot, follower));
      return [batch[0].hasContent, batch[0].display.text, batch[0].centerAcrossSelection];
    };
    expect(read()).toEqual([false, "", true]);
    expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "={1,2;3,4}"}]})).status).toBe("committed");
    const grown = session.snapshot();
    expect(read()).toEqual([true, "3", true]);
    expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "={1,2}"}]})).status).toBe("committed");
    expect(read()).toEqual([false, "", true]);
    expect(getWorkbookCellReadModel(grown, follower)).toMatchObject({hasContent: true, display: {text: "3"}, centerAcrossSelection: true});
  } finally {session.dispose();}
});
