import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookPrintSettingsCommand} from "../workbook-print-settings";
import {getWorkbookPageLayoutReadModel, getWorkbookPrintReadModel} from "../workbook-print-read-model";
import {getWorkbookPrintControlsReadModel} from "../workbook-print-controls";
const sheetId = "sheet-1";
const columns = {start: {row: 0, col: 0}, end: {row: 1048575, col: 2}};
const seed = [{row: 0, col: 0, input: "A1"}, {row: 2, col: 2, input: "C3"}];
it.each([
  {name: "A1:C3", writes: seed, areas: [columns], expected: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 2}}]},
  {name: "A300 inside", writes: [...seed, {row: 299, col: 0, input: "A300"}], areas: [columns], expected: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 299, col: 2}}]},
  {name: "G300 outside", writes: [...seed, {row: 299, col: 6, input: "G300"}], areas: [columns], expected: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 2}}]},
  {name: "B100:C110 starts at row 1", writes: [{row: 99, col: 1, input: "B100"}, {row: 109, col: 2, input: "C110"}], areas: [columns], expected: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 109, col: 2}}]},
  {name: "whole rows with Z2", writes: [{row: 1, col: 25, input: "Z2"}], areas: [{start: {row: 0, col: 0}, end: {row: 2, col: 16383}}], expected: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 25}}]},
  {name: "independent union", writes: [...seed, {row: 199, col: 4, input: "E200"}], areas: [columns, {start: {row: 0, col: 4}, end: {row: 1048575, col: 4}}], expected: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 2}}, {topLeft: {row: 0, col: 4}, bottomRight: {row: 199, col: 4}}]},
  {name: "empty sheet", writes: [], areas: [columns], expected: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 2}}]},
  {name: "whole sheet with A1:C3", writes: seed, areas: [{start: {row: 0, col: 0}, end: {row: 1048575, col: 16383}}], expected: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 2}}]},
  {name: "empty whole sheet", writes: [], areas: [{start: {row: 0, col: 0}, end: {row: 1048575, col: 16383}}], expected: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}}]},
])("derives both print region models: $name", async ({writes, areas, expected}) => {
  const session = createWorkbookSession({rows: 400, cols: 30}, () => {});
  try {
    if (writes.length) expect((await session.execute({kind: "cells.write", sheetId, writes})).status).toBe("committed");
    expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {printArea: areas}}))).status).toBe("committed");
    expect(getWorkbookPageLayoutReadModel(session.snapshot()).regions).toEqual(expected);
    const model = getWorkbookPrintReadModel(session.snapshot()); expect(model.sheets).toHaveLength(1);
    expect(model.sheets[0].regions).toEqual(expected);
    expect(model.sheets[0].settings.printArea).toEqual(areas);
  } finally {session.dispose();}
});
it.each([
  {kind: "cell fill", expected: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 299, col: 2}}]},
  {kind: "table", expected: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 49, col: 2}}]},
  {kind: "object", expected: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 299, col: 2}}]},
  {kind: "row format", expected: [{topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 2}}]},
])("includes print content extent for $kind", async ({kind, expected}) => {
  const session = createWorkbookSession({rows: 400, cols: 30}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: seed});
    await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {printArea: [columns]}}));
    if (kind === "cell fill") expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 299, col: 0, format: {bgColor: "#ff0000"}}]})).status).toBe("committed");
    if (kind === "table") expect((await session.execute({kind: "table.create", sheetId, name: "PrintTable", start: {row: 0, col: 0}, end: {row: 49, col: 2}})).status).toBe("committed");
    if (kind === "object") expect((await session.execute({kind: "chart.create", definition: {sheetId, name: "PrintChart", zIndex: 1,
      anchor: {cell: {row: 299, col: 0}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, orientation: "columns"}}}})).status).toBe("committed");
    if (kind === "row format") expect((await session.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 299, col: 0}, end: {row: 299, col: 16383}}], format: {bgColor: "#ff0000"}})).status).toBe("committed");
    expect(getWorkbookPageLayoutReadModel(session.snapshot()).regions).toEqual(expected);
    expect(getWorkbookPrintReadModel(session.snapshot()).sheets[0].regions).toEqual(expected);
  } finally {session.dispose();}
});
it("recomputes whole print regions after writes and undo without stale clipping", async () => {
  const session = createWorkbookSession({rows: 400, cols: 30}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: seed});
    await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {printArea: [columns]}}));
    const before = session.snapshot();
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 299, col: 0, input: "A300"}]});
    expect(getWorkbookPageLayoutReadModel(session.snapshot()).regions).toEqual([{topLeft: {row: 0, col: 0}, bottomRight: {row: 299, col: 2}}]);
    await session.undo();
    expect(getWorkbookPrintReadModel(session.snapshot()).sheets[0].regions).toEqual([{topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 2}}]);
    expect(getWorkbookPageLayoutReadModel(before).regions).toEqual([{topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 2}}]);
  } finally {session.dispose();}
});
it("stores header selection axes and publishes axis-form control labels", async () => {
  const session = createWorkbookSession({rows: 100, cols: 26}, () => {});
  try {
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 99, col: 2}, whole: "columns"}]});
    expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setPrintAreaFromSelection"}))).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(sheetId).printSettings?.printArea).toEqual([columns]);
    expect(getWorkbookPrintControlsReadModel(session.snapshot()).activeSheetPrintArea.rangeText).toBe("A:C");
    for (const [areas, label] of [
      [[columns, {start: {row: 0, col: 4}, end: {row: 1048575, col: 4}}], "A:C, E:E"],
      [[{start: {row: 0, col: 0}, end: {row: 1048575, col: 16383}}], "1:1048576"],
    ] as const) {
      await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {printArea: areas}}));
      expect(getWorkbookPrintControlsReadModel(session.snapshot()).activeSheetPrintArea.rangeText).toBe(label);
    }
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setPrintAreaFromSelection"}));
    expect(session.snapshot().workbook.sheet(sheetId).printSettings?.printArea).toEqual([{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]);
  } finally {session.dispose();}
});

it("sets print area from row headers 1:3 on a 26-column grid with exact undo/redo", async () => {
  const session = createWorkbookSession({rows: 100, cols: 26}, () => {});
  try {
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 25}, whole: "rows"}]});
    const before = session.snapshot().workbook.document();
    expect(getWorkbookPrintControlsReadModel(session.snapshot()).activeSheetPrintArea.rangeText).toBe("");
    expect((await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setPrintAreaFromSelection"}))).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(sheetId).printSettings?.printArea).toEqual([{start: {row: 0, col: 0}, end: {row: 2, col: 16383}}]);
    expect(getWorkbookPrintControlsReadModel(session.snapshot()).activeSheetPrintArea.rangeText).toBe("1:3");
    const after = session.snapshot().workbook.document();
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(getWorkbookPrintControlsReadModel(session.snapshot()).activeSheetPrintArea.rangeText).toBe("");
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(after);
    expect(getWorkbookPrintControlsReadModel(session.snapshot()).activeSheetPrintArea.rangeText).toBe("1:3");
  } finally {session.dispose();}
});

it("intersects tables and object anchors with each whole area", async () => {
  const session = createWorkbookSession({rows: 400, cols: 30}, () => {});
  try {
    expect((await session.execute({kind: "table.create", sheetId, name: "Crossing", start: {row: 49, col: 1}, end: {row: 59, col: 4}})).status).toBe("committed");
    expect((await session.execute({kind: "table.create", sheetId, name: "Outside", start: {row: 199, col: 6}, end: {row: 249, col: 7}})).status).toBe("committed");
    expect((await session.execute({kind: "chart.create", definition: {sheetId, name: "OutsideChart", zIndex: 1,
      anchor: {cell: {row: 299, col: 6}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {source: {kind: "range", sheetId, range: {start: {row: 49, col: 1}, end: {row: 59, col: 4}}, orientation: "columns"}}}})).status).toBe("committed");
    await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {printArea: [columns]}}));
    expect(getWorkbookPageLayoutReadModel(session.snapshot()).regions).toEqual([{topLeft: {row: 0, col: 0}, bottomRight: {row: 59, col: 2}}]);
    const printed = getWorkbookPrintReadModel(session.snapshot()); expect(printed.sheets).toHaveLength(1);
    expect(printed.sheets[0].regions).toEqual([{topLeft: {row: 0, col: 0}, bottomRight: {row: 59, col: 2}}]);
    expect(printed.sheets[0].sheetObjects).toEqual([]);
  } finally {session.dispose();}
});
