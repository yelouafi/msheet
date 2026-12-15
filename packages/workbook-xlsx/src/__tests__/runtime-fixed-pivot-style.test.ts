import {expect, it} from "vitest";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
import {readXlsx, writeXlsx} from "@msheet/xlsx";
import {readOoxmlArchive} from "@msheet/ooxml";
import {recognizeFixedPivotStyle} from "../xlsx-pivot-style";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

it.each([
  ["lightGreen", "MsheetPivotLightGreen", "#d9ead3", "#1f2937", "#f2f8ef", "#e2f0d9", "#edf6e9", "#f6fbf3"],
  ["mediumGreen", "MsheetPivotMediumGreen", "#548235", "#ffffff", "#e2f0d9", "#c6e0b4", "#e7f1e2", "#f2f8ee"],
  ["none", "MsheetPivotNone", null, null, null, null, null, null],
] as const)("exports and recognizes fixed Pivot %s by definition with flags, independent of palette", async (styleId, name, header, text, rowHeader, total, rowBand, columnBand) => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 12}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}],
      style: {styleId, showRowHeaders: false, showColumnHeaders: true, bandedRows: true, bandedColumns: true}}})).status).toBe("committed");
  const source = runtime.snapshot().document(), exported = await serializeRuntimeXlsxWorkbook(source);
  const {workbook} = await readXlsx(exported.bytes);
  expect(workbook.customTableStyles).toHaveLength(1);
  const definition = workbook.customTableStyles![0];
  expect(definition).toMatchObject({name, pivot: true, table: false});
  const elements = definition.elements.map(item => ({type: item.type, size: item.size, style: workbook.differentialStyles![item.differentialStyleIndex!]}));
  expect(elements).toEqual(styleId === "none" ? [] : [
    {type: "firstColumnStripe", size: 1, style: {fillColor: columnBand}},
    {type: "secondColumnStripe", size: 1, style: {}},
    {type: "firstRowStripe", size: 1, style: {fillColor: rowBand}},
    {type: "secondRowStripe", size: 1, style: {}},
    {type: "firstColumn", size: undefined, style: {fillColor: rowHeader}},
    {type: "headerRow", size: undefined, style: {fillColor: header, font: {bold: true, color: text}}},
    ...["firstSubtotalColumn", "secondSubtotalColumn", "thirdSubtotalColumn", "firstSubtotalRow", "secondSubtotalRow", "thirdSubtotalRow", "firstRowSubheading", "secondRowSubheading", "thirdRowSubheading", "lastColumn", "totalRow"].map(type => ({type, size: undefined, style: {fillColor: total, font: {bold: true}}})),
  ]);
  const pivot = workbook.sheets[0].pivotTables![0];
  expect(pivot.style).toMatchObject({name, showRowHeaders: false, showColumnHeaders: true, bandedRows: true, bandedColumns: true});
  const archive = await readOoxmlArchive(exported.bytes);
  const xml = new TextDecoder().decode(archive.parts.get("xl/styles.xml"));
  expect(xml).toContain(`name="${name}" pivot="1" table="0"`);
  expect(xml.match(/<dxf[ >][\s\S]*?<\/dxfs>/)?.[0] ?? "").not.toContain("theme=");
  const imported = await parseRuntimeXlsxWorkbook(exported.bytes);
  expect(Object.values(imported.document.pivotTables)).toHaveLength(1);
  expect(Object.values(imported.document.pivotTables)[0].definition.style).toEqual({styleId, showRowHeaders: false, showColumnHeaders: true, bandedRows: true, bandedColumns: true});
  expect(imported.warnings.filter(item => /style.*approximated/.test(item.message))).toEqual([]);
  if (styleId !== "none") {
    const absentEmpty = {...definition, elements: definition.elements.map(item => item.type === "secondRowStripe" || item.type === "secondColumnStripe" ? {type: item.type, size: item.size} : item)};
    const emptyResult = await parseRuntimeXlsxWorkbook(await writeXlsx({...workbook, customTableStyles: [absentEmpty]}));
    expect(emptyResult.warnings.filter(item => /style.*approximated/.test(item.message))).toEqual([]);
    expect(Object.values(emptyResult.document.pivotTables)).toHaveLength(1);
    expect(Object.values(emptyResult.document.pivotTables)[0].definition.style.styleId).toBe(styleId);
    const absentHeader = {...definition, elements: definition.elements.map(item => item.type === "headerRow" ? {type: item.type} : item)};
    const headerResult = await parseRuntimeXlsxWorkbook(await writeXlsx({...workbook, customTableStyles: [absentHeader]}));
    expect(headerResult.warnings.filter(item => /style.*approximated/.test(item.message))).toHaveLength(1);
  }
  const alternate = await serializeRuntimeXlsxWorkbook({...source, colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, accent1: "#ff0000", dk1: "#404040"}}});
  const other = await readOoxmlArchive(alternate.bytes);
  expect(new TextDecoder().decode(other.parts.get("xl/styles.xml"))).toBe(xml);
  for (const changed of [
    {...workbook, customTableStyles: [{...definition, table: true}]},
    {...workbook, customTableStyles: [{...definition, pivot: false}]},
    ...(styleId === "none" ? [] : [{...workbook, differentialStyles: workbook.differentialStyles!.map((style, index) => index === definition.elements[0].differentialStyleIndex ? {font: {color: "#ff0000"}} : style)}]),
  ]) {
    const result = await parseRuntimeXlsxWorkbook(await writeXlsx(changed));
    expect(result.warnings.filter(item => /style.*approximated/.test(item.message))).toHaveLength(1);
  }
  const renamed = {...workbook, customTableStyles: [{...definition, name: "OtherName"}], sheets: workbook.sheets.map(sheet => ({...sheet, pivotTables: sheet.pivotTables?.map(item => ({...item, style: {...item.style, name: "OtherName"}}))}))};
  const recognized = await parseRuntimeXlsxWorkbook(await writeXlsx(renamed));
  expect(Object.values(recognized.document.pivotTables)[0].definition.style.styleId).toBe(styleId);
  expect(recognized.warnings.filter(item => /style.*approximated/.test(item.message))).toEqual([]);
  if (styleId === "mediumGreen") for (const [builtin, expectedId, warnings] of [["PivotStyleLight16", "lightGreen", 0], ["PivotStyleMedium4", "mediumGreen", 1]] as const) {
    const bytes = await writeXlsx({...workbook, customTableStyles: undefined, sheets: workbook.sheets.map(sheet => ({...sheet,
      pivotTables: sheet.pivotTables?.map(item => ({...item, style: {...item.style, name: builtin}}))}))});
    const result = await parseRuntimeXlsxWorkbook(bytes);
    expect(Object.values(result.document.pivotTables)).toHaveLength(1);
    expect(Object.values(result.document.pivotTables)[0].definition.style.styleId).toBe(expectedId);
    expect(result.warnings.filter(item => /style.*approximated/.test(item.message))).toHaveLength(warnings);
  }
  runtime.dispose();
});

async function pivotWorkbook(styleId: "none" | "lightGreen" | "mediumGreen") {
  const runtime = createWorkbookRuntime({rows: 12, cols: 12}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 5},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}],
        style: {styleId, showRowHeaders: false, showColumnHeaders: true, bandedRows: true, bandedColumns: true}}})).status).toBe("committed");
    return (await readXlsx((await serializeRuntimeXlsxWorkbook(runtime.snapshot().document())).bytes)).workbook;
  } finally { runtime.dispose(); }
}

it.each([
  ["lightGreen", "omitted size"], ["lightGreen", "omitted empty stripes"], ["lightGreen", "both"],
  ["mediumGreen", "omitted size"], ["mediumGreen", "omitted empty stripes"], ["mediumGreen", "both"],
] as const)("recognizes equivalent fixed Pivot %s with %s without approximation", async (styleId, omission) => {
  const workbook = await pivotWorkbook(styleId), definition = workbook.customTableStyles![0];
  expect(workbook.customTableStyles).toHaveLength(1);
  const elements = definition.elements
    .filter(item => omission === "omitted size" || !["secondRowStripe", "secondColumnStripe"].includes(item.type))
    .map(({size, ...item}) => omission !== "omitted empty stripes" && item.type.endsWith("Stripe") ? item : {...item, ...(size === undefined ? {} : {size})});
  expect(elements).toHaveLength(omission === "omitted size" ? 17 : 15);
  const result = await parseRuntimeXlsxWorkbook(await writeXlsx({...workbook, customTableStyles: [{...definition, elements}]}));
  expect(result.warnings.filter(item => /style.*approximated/.test(item.message))).toEqual([]);
  expect(Object.values(result.document.pivotTables)).toHaveLength(1);
  expect(Object.values(result.document.pivotTables)[0].definition.style).toEqual({styleId, showRowHeaders: false, showColumnHeaders: true, bandedRows: true, bandedColumns: true});
});

it.each(["lightGreen", "mediumGreen"] as const)("rejects changed or ambiguous fixed Pivot %s definitions", async styleId => {
  const workbook = await pivotWorkbook(styleId), definition = workbook.customTableStyles![0];
  expect(definition.elements).toHaveLength(17);
  const variants = [
    {...definition, elements: definition.elements.map(item => item.type === "firstRowStripe" ? {...item, size: 2} : item)},
    {...definition, elements: definition.elements.map(item => item.type === "headerRow" ? {...item, size: 1} : item)},
    {...definition, elements: definition.elements.map(item => item.type === "secondRowStripe" ? {...item, differentialStyleIndex: definition.elements[0].differentialStyleIndex} : item)},
    {...definition, elements: [...definition.elements, {type: "wholeTable", differentialStyleIndex: definition.elements[0].differentialStyleIndex}]},
    {...definition, elements: [...definition.elements, definition.elements[0]]},
    {...definition, elements: definition.elements.filter(item => item.type !== "headerRow")},
  ];
  expect(variants).toHaveLength(6);
  for (const changed of variants) {
    const changedWorkbook = {...workbook, customTableStyles: [changed]};
    expect(recognizeFixedPivotStyle(changedWorkbook, definition.name)).toBeUndefined();
    // The standalone boundary rejects duplicate roles before adapter mapping.
    if (changed.elements.length === 18 && changed.elements[17].type === "firstColumnStripe") {
      await expect(parseRuntimeXlsxWorkbook(await writeXlsx(changedWorkbook))).rejects.toThrow("Invalid custom table style element.");
      continue;
    }
    const result = await parseRuntimeXlsxWorkbook(await writeXlsx(changedWorkbook));
    expect(result.warnings.filter(item => /style.*approximated/.test(item.message))).toHaveLength(1);
    expect(Object.values(result.document.pivotTables)).toHaveLength(1);
    expect(Object.values(result.document.pivotTables)[0].definition.style).toEqual({styleId: "lightGreen", showRowHeaders: false, showColumnHeaders: true, bandedRows: true, bandedColumns: true});
  }
  const changedColor = {...workbook, differentialStyles: workbook.differentialStyles!.map((style, index) =>
    index === definition.elements[0].differentialStyleIndex ? {...style, fillColor: "#123456"} : style)};
  expect(recognizeFixedPivotStyle(changedColor, definition.name)).toBeUndefined();
  const colorResult = await parseRuntimeXlsxWorkbook(await writeXlsx(changedColor));
  expect(colorResult.warnings.filter(item => /style.*approximated/.test(item.message))).toHaveLength(1);
  expect(Object.values(colorResult.document.pivotTables)).toHaveLength(1);
  expect(Object.values(colorResult.document.pivotTables)[0].definition.style.styleId).toBe("lightGreen");
});


it("keeps the none Pivot recipe empty instead of guessing from empty stripe roles", async () => {
  const workbook = await pivotWorkbook("none"), definition = workbook.customTableStyles![0];
  expect(definition.elements).toEqual([]);
  const changed = {...workbook, customTableStyles: [{...definition, elements: [{type: "secondRowStripe"}, {type: "secondColumnStripe"}]}]};
  expect(recognizeFixedPivotStyle(changed, definition.name)).toBeUndefined();
  const result = await parseRuntimeXlsxWorkbook(await writeXlsx(changed));
  expect(result.warnings.filter(item => /style.*approximated/.test(item.message))).toHaveLength(1);
  expect(Object.values(result.document.pivotTables)).toHaveLength(1);
  expect(Object.values(result.document.pivotTables)[0].definition.style.styleId).toBe("lightGreen");
});
