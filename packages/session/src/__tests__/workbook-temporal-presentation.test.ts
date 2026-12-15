import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookCellReadModel, getWorkbookCellReadModels} from "../workbook-cell-read-model";
import {getWorkbookTableFilterHeadersReadModel} from "../workbook-table-filter";
import {getWorkbookTableFilterMenuReadModel} from "../workbook-table-filter-menu";
import {formatCellDisplay} from "../cell-display";

it("keeps temporal format semantics in grid, clipboard and filter labels across locale changes", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5, settings: {locale: "en-US"}}, () => {});
  const sheetId = "sheet-1", coord = {row: 1, col: 0};
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Date"}, {...coord, input: "2/1/2024"}]});
    await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: coord});
    const before = session.snapshot();
    expect(getWorkbookCellReadModel(before, coord).display.text).toBe("2/1/2024");
    await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR"}});
    const current = session.snapshot(), document = current.workbook.document();
    expect(getWorkbookCellReadModel(current, coord).display.text).toBe("01/02/2024");
    expect(getWorkbookCellReadModels(current, {topLeft: coord, bottomRight: coord})[0].display.text).toBe("01/02/2024");
    session.select(sheetId, {activeCell: coord, ranges: [{start: coord, end: coord}]});
    expect(session.copySelection()).toMatchObject({status: "copied", text: "01/02/2024"});
    const header = getWorkbookTableFilterHeadersReadModel(current)[0];
    const menu = getWorkbookTableFilterMenuReadModel(current, header.tableId, header.columnId);
    expect(menu).toMatchObject({status: "available", options: [{label: "01/02/2024", criterion: {type: "equals", value: 45323}}]});
    expect(session.snapshot().workbook.document()).toEqual(document);
    expect(getWorkbookCellReadModel(before, coord).display.text).toBe("2/1/2024");
    await session.execute({kind: "cells.format", sheetId, writes: [{...coord, format: {displayFormat: "0.00"}}]});
    expect(getWorkbookCellReadModel(session.snapshot(), coord).display.text).toBe("45323,00");
  } finally {session.dispose();}
});

it("uses effective formats rather than temporal provenance in display cache entries", () => {
  const scalar = {input: "2/1/2024", value: {kind: "number" as const, value: 45323}};
  const temporal = {...scalar, source: {kind: "temporal" as const, temporalKind: "date" as const}};
  expect(formatCellDisplay(scalar, "fr-FR").text).toBe("45323");
  expect(formatCellDisplay(temporal, "fr-FR")).toBe(formatCellDisplay(scalar, "fr-FR"));
  expect(formatCellDisplay({...temporal, format: {displayFormat: "m/d/yy"}}, "fr-FR").text).toBe("01/02/2024");
  expect(formatCellDisplay(scalar, "fr-FR").text).toBe("45323");
  expect(formatCellDisplay({...temporal, format: {displayFormat: "0"}}, "fr-FR").text).toBe("45323");
});
