import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "@msheet/renderer";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
import {readXlsx} from "@msheet/xlsx";
import {serializeRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";

it("actual grid and export preserve font0 inheritance for Pivot body/totals, fixed headers and authored font overrides", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1";
  expect((await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: OFFICE_COLOR_THEME, colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#cc0000"}}})).status).toBe("committed");
  expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Sales"}, {row: 1, col: 0, input: "North"}, {row: 1, col: 1, input: "10"}]})).status).toBe("committed");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}],
      style: {styleId: "mediumGreen", showRowHeaders: true, showColumnHeaders: true, bandedRows: true, bandedColumns: false}}})).status).toBe("committed");
  expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 1, format: {textColor: "#123456"}}]})).status).toBe("committed");
  const cells = createWorkbookGridFrame(session.snapshot(), {width: 1100, height: 600, scrollLeft: 0, scrollTop: 0}).frame.cellPanes.flatMap(pane => pane.cells);
  const controls = cells.filter(cell => cell.bounds.topLeft.col >= 4 && cell.bounds.topLeft.col <= 5 && cell.bounds.topLeft.row <= 2);
  expect(controls).toHaveLength(6);
  expect(controls.map(cell => [cell.bounds.topLeft.row, cell.bounds.topLeft.col, cell.textColor])).toEqual([
    [0, 4, "#ffffff"], [0, 5, "#ffffff"], [1, 4, "#cc0000"], [1, 5, "#cc0000"], [2, 4, "#cc0000"], [2, 5, "#cc0000"],
  ]);
  const authored = cells.filter(cell => cell.bounds.topLeft.row === 1 && cell.bounds.topLeft.col === 1);
  expect(authored).toHaveLength(1); expect(authored[0].textColor).toBe("#123456");
  const exported = await serializeRuntimeXlsxWorkbook(session.snapshot().workbook.document()), {workbook} = await readXlsx(exported.bytes);
  expect(workbook.defaultFontColor).toEqual({kind: "theme", slot: "dk1"}); expect(workbook.colorTheme?.colors.dk1).toBe("#cc0000");
  expect(workbook.customTableStyles).toHaveLength(1);
  const styles = workbook.customTableStyles![0].elements.map(element => ({type: element.type, style: workbook.differentialStyles![element.differentialStyleIndex!]}));
  expect(styles).toHaveLength(17);
  expect(styles.filter(item => item.style.font?.color !== undefined)).toEqual([{type: "headerRow", style: {fillColor: "#548235", font: {bold: true, color: "#ffffff"}}}]);
  expect(styles.find(item => item.type === "totalRow")?.style).toEqual({fillColor: "#c6e0b4", font: {bold: true}});
  const saved = workbook.sheets[0].cells.filter(cell => cell.row === 1 && cell.col === 1);
  expect(saved).toHaveLength(1); expect(workbook.styles[saved[0].styleIndex!].font?.color).toBe("#123456");
  session.dispose();
});
