import {createPivotRangeSource, SpreadsheetEngine} from "@msheet/workbook";

export function createRichWorkbook(): SpreadsheetEngine {
  const engine = new SpreadsheetEngine({
    cols: 16,
    currencySymbol: "€",
    dateOrderPreference: "dmy",
    decimalSeparator: ",",
    functionLanguage: "en",
    locale: "fr-FR",
    persistence: null,
    rows: 40,
    thousandsSeparator: " ",
  });
  const dataSheetId = engine.getState().sheetOrder[0]!;
  const reportSheetId = engine.addSheet();
  [
    ["Region", "Product", "Sales"],
    ["East", "Apples", "10"],
    ["East", "Pears", "20"],
    ["West", "Apples", "5"],
  ].forEach((values, row) => {
    values.forEach((value, col) => engine.setCellInput(dataSheetId, row, col, value));
  });
  engine.setCellInput(dataSheetId, 0, 4, "=C2+C3+C4");
  engine.defineNamedRange("SalesData", {
    sheetId: dataSheetId,
    start: { row: 0, col: 0 },
    end: { row: 3, col: 2 },
  });
  const table = engine.createTableFromRange(dataSheetId, {
    topLeft: { row: 0, col: 0 },
    bottomRight: { row: 3, col: 2 },
  }, { name: "Orders" });
  if (!table) throw new Error("Expected table creation.");
  engine.setFilterTargetColumnCriterion(
    { kind: "table", sheetId: dataSheetId, tableId: table.id },
    0,
    { type: "equals", value: "East" },
  );
  engine.addConditionalFormatRule(dataSheetId, {
    ranges: [{ start: { row: 1, col: 2 }, end: { row: 3, col: 2 } }],
    condition: { type: "cellValue", operator: "greaterThan", value: 9 },
    format: { bgColor: "#dcfce7" },
  });
  engine.setWorksheetPrintSettings(dataSheetId, {
    orientation: "landscape",
    paperSize: { kind: "preset", id: "a4" },
    printGridlines: true,
    scaling: { kind: "fit-width" },
    printArea: [{ start: { row: 0, col: 0 }, end: { row: 8, col: 3 } }],
    manualRowBreaks: [4, 8],
    manualColumnBreaks: [2],
    repeatRows: { start: 0, end: 1 },
    repeatColumns: { start: 0, end: 0 },
    headerFooter: {
      header: { left: { kind: "sheet-name" }, right: { kind: "date" } },
      footer: { center: { kind: "page-number" } },
    },
  });
  engine.createChartSheetObject(dataSheetId, {
    anchor: { cell: { row: 6, col: 1 }, width: 420, height: 240 },
    chart: {
      source: {
        kind: "range",
        orientation: "columns",
        sheetId: dataSheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
      },
      type: "column",
    },
    title: "Sales by region",
  });

  const sourceId = "native-pivot-source";
  engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
    sheetId: dataSheetId,
  }));
  const pivot = engine.createPivotTable({
    anchor: { row: 2, col: 0 },
    definition: {
      columnFieldIds: [`${sourceId}:field:2`],
      filters: [],
      measures: [{
        caption: "Sum of Sales",
        id: "sales-sum",
        sourceFieldId: `${sourceId}:field:3`,
        summarizeBy: "sum",
      }],
      rowFieldIds: [`${sourceId}:field:1`],
    },
    sheetId: reportSheetId,
    sourceId,
  });
  if (!pivot.ok) throw new Error("Expected PivotTable creation.");
  engine.rememberCustomColor("#123456");
  return engine;
}
