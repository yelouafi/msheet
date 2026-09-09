import {expect, it} from "vitest";
import {SpreadsheetEngine} from "@msheet/workbook";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
const adapter = new RuntimeMsheetFormatAdapter({});
it.each([0, 1])("migrates legacy border owners using effective worksheet grids in native version %s", async version => {
  const engine = new SpreadsheetEngine({rows: 60, cols: 16, persistence: null});
  const sheetId = engine.getState().sheetOrder[0]!;
  const bytes = (input: unknown) => new TextEncoder().encode(JSON.stringify({format: "msheet", version,
    [version === 0 ? "workbook" : "document"]: input}));
  for (const scenario of ["override", "internal", "default"]) {
    const document = JSON.parse(JSON.stringify(engine.createWorkbookDocument())), sheet = document.sheets[sheetId];
    const style = scenario === "override" ? {color: "#2563eb", width: 2, lineStyle: "dashed"}
      : scenario === "internal" ? {color: "#dc2626", width: 1, lineStyle: "double"}
      : {color: "#111827", width: 1, lineStyle: "solid"};
    const contribution = {style, order: 0};
    let expected;
    if (scenario === "override") {
      document.config = {rows: 9, cols: 8}; sheet.gridRows = 4; sheet.gridCols = 5;
      sheet.borderEdges = Object.fromEntries(["h:0:0", "h:4:1", "v:0:2", "v:5:3"].map(key => [key, style]));
      expected = {"h:0:0": {end: contribution}, "h:4:1": {start: contribution}, "v:0:2": {end: contribution}, "v:5:3": {start: contribution}};
    } else if (scenario === "internal") {
      sheet.borderEdges = {"h:1:0": style}; expected = {"h:1:0": {start: contribution, end: contribution}};
    } else {
      document.config = {rows: 5, cols: 6}; delete sheet.gridRows; delete sheet.gridCols;
      sheet.borderEdges = {"h:5:0": style, "v:6:0": style};
      expected = {"h:5:0": {start: contribution}, "v:6:0": {start: contribution}};
    }
    const original = structuredClone(document), imported = await adapter.import(bytes(document));
    expect(imported.document.sheets[sheetId].borderEdges, scenario).toEqual(expected);
    expect(document).toEqual(original);
    expect((await adapter.import((await adapter.export(imported.document)).bytes)).document).toEqual(imported.document);
    for (const edge of [{...style, width: 0}, {...style, lineStyle: "ridge"}, {...style, extra: true}]) {
      const malformed = structuredClone(document); malformed.sheets[sheetId].borderEdges = {"h:1:0": edge};
      await expect(adapter.import(bytes(malformed))).rejects.toMatchObject({code: "invalid-document"});
    }
  }
});
