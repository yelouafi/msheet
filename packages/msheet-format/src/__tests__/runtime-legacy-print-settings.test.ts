import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";

it.each([0, 1])("preserves per-sheet printing and restores absent settings in native version %s", async version => {
  const settings = {
    orientation: "landscape", paperSize: {kind: "preset", id: "letter"},
    margins: {kind: "preset", id: "narrow"}, scaling: {kind: "fit-width"},
    printGridlines: true, printHeadings: false,
    printArea: [{start: {row: 1, col: 1}, end: {row: 8, col: 5}}],
    manualRowBreaks: [4, 8], manualColumnBreaks: [3],
    repeatRows: {start: 0, end: 1}, repeatColumns: {start: 0, end: 0},
    headerFooter: {header: {left: {kind: "workbook-name"}}, footer: {center: {kind: "page-number"}}},
  };
  const sheet = (id: string) => ({id, name: id, cells: {}, borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {}});
  // Fixed historical data stays usable after the legacy engine is retired.
  const document = {config: {rows: 20, cols: 10}, sheetOrder: ["first", "second"],
    sheets: {first: sheet("first"), second: {...sheet("second"), printSettings: settings}},
    namedRanges: {}, tables: {}};
  const bytes = new TextEncoder().encode(JSON.stringify({format: "msheet", version,
    [version === 0 ? "workbook" : "document"]: document}));
  const adapter = new RuntimeMsheetFormatAdapter({});
  const imported = await adapter.import(bytes);
  expect(imported.document.sheets.second.printSettings).toEqual(settings);
  expect(imported.document.sheets.first.printSettings ?? DEFAULT_WORKSHEET_PRINT_SETTINGS).toEqual(DEFAULT_WORKSHEET_PRINT_SETTINGS);
  expect((await adapter.import((await adapter.export(imported.document)).bytes)).document).toEqual(imported.document);
});
