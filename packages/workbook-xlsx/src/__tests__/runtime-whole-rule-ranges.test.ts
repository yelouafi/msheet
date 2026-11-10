import {expect, it} from "vitest";
import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {readXlsx} from "@msheet/xlsx";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

const sheetId = "sheet-1";
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
async function bytes(name: string) {
  const module = "node:fs/promises", {readFile} = await import(module);
  return new Uint8Array(await readFile(new URL(`../../test-data/whole-rule-ranges/${name}.xlsx`, import.meta.url)));
}
async function commit(rt: WorkbookRuntime, command: WorkbookCommand) {
  const result = await rt.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed"); return result;
}
function native(document: Parameters<typeof loadWorkbookRuntime>[0], maxCellReads?: number) {
  const loaded = loadWorkbookRuntime(document, {calculationLimits: {maxCellReads}}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded)); return loaded.runtime;
}
it.each([undefined, 200000])("X1 imports whole rules without grid growth and reloads native (reads=%s)", async maxCellReads => {
  const input = await bytes("s4r3save"), options = {calculationLimits: {maxCellReads}};
  const imported = await parseRuntimeXlsxWorkbook(input, options), sheet = imported.document.sheets[sheetId];
  const archive = await readOoxmlArchive(input), parts = new Map(archive.parts), path = "xl/worksheets/sheet1.xml";
  parts.set(path, new TextEncoder().encode(new TextDecoder().decode(parts.get(path))
    .replace(/<conditionalFormatting\b[\s\S]*?<\/conditionalFormatting>/g, "").replace(/<dataValidations\b[\s\S]*?<\/dataValidations>/g, "")));
  const stripped = await parseRuntimeXlsxWorkbook(await writeOoxmlArchive(createOoxmlPackage(parts)), options);
  expect([sheet.gridRows, sheet.gridCols]).toEqual([100, 26]);
  expect([sheet.gridRows, sheet.gridCols]).toEqual([stripped.document.sheets[sheetId].gridRows, stripped.document.sheets[sheetId].gridCols]);
  expect(sheet.conditionalFormats).toHaveLength(3);
  expect(sheet.conditionalFormats!.map(r => [r.ranges, r.formulaAnchor, r.condition])).toEqual([
    [[area(0, 2, 1048575)], {row: 0, col: 2}, {type: "formula", formula: "=C1>5"}],
    [[area(4, 0, 4, 16383)], {row: 4, col: 0}, {type: "formula", formula: "=A5>5"}],
    [[area(0, 4, 1048575)], {row: 0, col: 4}, {type: "formula", formula: "=E1>5"}],
  ]);
  expect(sheet.dataValidationRules).toHaveLength(1);
  expect(sheet.dataValidationRules![0]).toMatchObject({ranges: [area(0, 3, 1048575)], condition: {kind: "number", mode: "wholeNumber", operator: "between", operand: {kind: "literal", value: 1}, operand2: {kind: "literal", value: 9}}});
  const rt = native(imported.document, maxCellReads);
  try {expect(rt.snapshot().document()).toEqual(imported.document);} finally {rt.dispose();}
});

it.each([undefined, 200000])("X2 imports Excel cut/shift rules, anchors and evaluation (reads=%s)", async maxCellReads => {
  for (const name of ["P1", "P5", "I1", "I4"] as const) {
    const imported = await parseRuntimeXlsxWorkbook(await bytes(name), {calculationLimits: {maxCellReads}}), rt = native(imported.document, maxCellReads);
    try {
      const sheet = rt.snapshot().document().sheets[sheetId];
      expect([sheet.gridRows, sheet.gridCols]).toEqual([100, 26]);
      if (name === "P5") {
        expect(sheet.dataValidationRules).toHaveLength(2);
        expect(sheet.dataValidationRules!.map(r => [r.ranges, r.condition])).toEqual([
          [[area(5, 2, 1048575), area(0, 4, 3)], {kind: "customFormula", formula: "=C2>0", formulaAnchor: {row: 0, col: 2}}],
          [[area(4, 4)], {kind: "customFormula", formula: "=C6>0", formulaAnchor: {row: 4, col: 4}}],
        ]);
        const source = sheet.dataValidationRules![0];
        const definition = {ranges: source.ranges, condition: source.condition, allowBlank: source.allowBlank, invalidBehavior: "allow" as const};
        await commit(rt, {kind: "dataValidation.update", sheetId, ruleId: source.id, definition});
        await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 1, col: 4, input: "9"}, {row: 6, col: 2, input: "9"}]});
        await commit(rt, {kind: "dataValidation.update", sheetId, ruleId: source.id, definition: {...definition, invalidBehavior: "reject"}});
        expect((await rt.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "1"}]})).status).toBe("committed");
        expect((await rt.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 4, input: "1"}]})).status).toBe("rejected");
        await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 5, col: 2, input: "9"}]});
        await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 4, col: 4, input: "1"}]});
      } else {
        expect(sheet.conditionalFormats).toHaveLength(2);
        expect(sheet.conditionalFormats!.map(r => [r.ranges, r.formulaAnchor, r.condition])).toEqual(name === "P1" ? [
          [[area(5, 2, 1048575), area(0, 4, 3)], {row: 0, col: 2}, {type: "formula", formula: "=C2>5"}],
          [[area(4, 4)], {row: 4, col: 4}, {type: "formula", formula: "=C6>5"}],
        ] : name === "I1" ? [
          [[area(0, 2, 2), area(5, 2, 1048575)], {row: 0, col: 2}, {type: "formula", formula: "=C2>5"}],
          [[area(3, 2, 4)], {row: 3, col: 2}, {type: "formula", formula: "=C6>5"}],
        ] : [
          [[area(4, 0), area(4, 3, 4, 16383)], {row: 4, col: 0}, {type: "formula", formula: "=B5>0"}],
          [[area(4, 1, 4, 2)], {row: 4, col: 1}, {type: "formula", formula: "=D5>0"}],
        ]);
        if (name === "P1") {
          // These Excel saves have no DXF. Apply a visible style through the
          // supported update command, retaining the imported conditions/anchors.
          for (const rule of sheet.conditionalFormats!) await commit(rt, {kind: "conditionalFormat.update", sheetId, ruleId: rule.id,
            definition: {ranges: rule.ranges, formulaAnchor: rule.formulaAnchor, condition: rule.condition, stopIfTrue: rule.stopIfTrue, format: {bold: true}}});
          await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 1, col: 4, input: "9"}, {row: 6, col: 2, input: "9"}, {row: 5, col: 2, input: "0"}]});
          expect([rt.snapshot().format(sheetId, {row: 5, col: 2}).format?.bold, rt.snapshot().format(sheetId, {row: 0, col: 4}).format?.bold,
            rt.snapshot().format(sheetId, {row: 4, col: 4}).format?.bold]).toEqual([true, true, undefined]);
          await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 5, col: 2, input: "9"}, {row: 1, col: 4, input: "0"}]});
          expect([rt.snapshot().format(sheetId, {row: 5, col: 2}).format?.bold, rt.snapshot().format(sheetId, {row: 0, col: 4}).format?.bold,
            rt.snapshot().format(sheetId, {row: 4, col: 4}).format?.bold]).toEqual([true, undefined, true]);
        }
      }
    } finally {rt.dispose();}
  }
});

it.each([undefined, 200000])("X4 exports unbound whole CF/DV as explicit ranges (reads=%s)", async maxCellReads => {
  const imported = await parseRuntimeXlsxWorkbook(await bytes("s4r3save"), {calculationLimits: {maxCellReads}});
  const exported = await serializeRuntimeXlsxWorkbook(imported.document, {calculationLimits: {maxCellReads}});
  const archive = await readOoxmlArchive(exported.bytes), xml = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
  for (const text of ['sqref="C1:C1048576"', '<formula>C1&gt;5</formula>', 'sqref="A5:XFD5"', 'sqref="D1:D1048576"']) expect(xml).toContain(text);
  const raw = await readXlsx(exported.bytes);
  expect(raw.workbook.sheets[0].conditionalFormats).toHaveLength(3); expect(raw.workbook.sheets[0].dataValidations).toHaveLength(1);
});

function normalized(sheet: Awaited<ReturnType<typeof readXlsx>>["workbook"]["sheets"][number]) {
  return {cf: (sheet.conditionalFormats ?? []).map(r => [r.ranges.map(a => JSON.stringify(a)).sort(), r.condition]).sort((a, b) => JSON.stringify(a).localeCompare(JSON.stringify(b))),
    dv: (sheet.dataValidations ?? []).map(r => [r.ranges.map(a => JSON.stringify(a)).sort(), r.formula1, r.formula2]).sort((a, b) => JSON.stringify(a).localeCompare(JSON.stringify(b)))};
}
it.each([undefined, 200000])("X9 Excel import/export retains normalized range/formula sets (reads=%s)", async maxCellReads => {
  const fixtures = [["I1", 1, 2, 0], ["P1", 1, 2, 0], ["P5", 1, 0, 2], ["I4", 1, 2, 0], ["s4r3struct", 3, 3, 0]] as const;
  expect(fixtures).toHaveLength(5);
  for (const [name, sheets, cf, dv] of fixtures) {
    const input = await bytes(name), original = await readXlsx(input), imported = await parseRuntimeXlsxWorkbook(input, {calculationLimits: {maxCellReads}});
    const output = await readXlsx((await serializeRuntimeXlsxWorkbook(imported.document, {calculationLimits: {maxCellReads}})).bytes);
    expect(output.workbook.sheets).toHaveLength(sheets); expect(original.workbook.sheets).toHaveLength(sheets);
    for (let i = 0; i < sheets; i++) {
      expect(output.workbook.sheets[i].conditionalFormats ?? []).toHaveLength(cf);
      expect(output.workbook.sheets[i].dataValidations ?? []).toHaveLength(dv);
      expect(normalized(output.workbook.sheets[i])).toEqual(normalized(original.workbook.sheets[i]));
    }
  }
});

it.each([undefined, 200000])("X5 exports whole bound shift/cut runs at the union bounding box (reads=%s)", async maxCellReads => {
  for (const scenario of ["I1", "P1", "P5"] as const) {
    const rt = createWorkbookRuntime({rows: 100, cols: 26, calculationLimits: {maxCellReads}}, () => {});
    try {
      if (scenario === "P5") await commit(rt, {kind: "dataValidation.create", sheetId, definition: {ranges: [area(0, 2, 1048575)],
        condition: {kind: "customFormula", formula: "=C2>0", formulaAnchor: {row: 0, col: 2}}, allowBlank: true, invalidBehavior: "reject"}});
      else await commit(rt, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(0, 2, 1048575)],
        condition: {type: "formula", formula: "=C2>5"}, format: {bold: true}}});
      await commit(rt, scenario === "I1" ? {kind: "range.shiftCells", sheetId, range: area(4, 2), axis: "row", operation: "insert"}
        : {kind: "range.move", sourceSheetId: sheetId, sourceRange: area(0, 2, 4), targetSheetId: sheetId, targetStart: {row: 0, col: 4}});
      const before = rt.snapshot(), exported = await serializeRuntimeXlsxWorkbook(before.document(), {calculationLimits: {maxCellReads}}), raw = await readXlsx(exported.bytes);
      const sheet = raw.workbook.sheets[0];
      if (scenario === "P5") {
        expect(sheet.dataValidations).toHaveLength(2);
        expect(sheet.dataValidations!.map(r => [[...r.ranges].sort((a, b) => a.start.row - b.start.row || a.start.col - b.start.col), r.formula1])).toEqual([
          [[area(0, 4, 3), area(5, 2, 1048575)], "C2>0"], [[area(4, 4)], "C6>0"],
        ]);
      } else {
        expect(sheet.conditionalFormats).toHaveLength(2);
        expect(sheet.conditionalFormats!.map(r => [[...r.ranges].sort((a, b) => a.start.row - b.start.row || a.start.col - b.start.col), r.condition])).toEqual(scenario === "I1" ? [
          [[area(0, 2, 2), area(5, 2, 1048575)], {type: "formula", expression: "C2>5"}],
          [[area(3, 2, 4)], {type: "formula", expression: "C6>5"}],
        ] : [
          [[area(0, 4, 3), area(5, 2, 1048575)], {type: "formula", expression: "C2>5"}],
          [[area(4, 4)], {type: "formula", expression: "C6>5"}],
        ]);
      }
      expect(exported.warnings).toEqual([]); expect(rt.snapshot()).toBe(before);
    } finally {rt.dispose();}
  }
});

it.each([undefined, 200000])("X7 exports an updated whole off-start between condition without enumeration (reads=%s)", async maxCellReads => {
  const rt = createWorkbookRuntime({rows: 100, cols: 26, calculationLimits: {maxCellReads}}, () => {});
  try {
    await commit(rt, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(0, 2, 1048575, 4)], formulaAnchor: {row: 0, col: 4},
      condition: {type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: "=E2"}}, format: {bold: true}}});
    await commit(rt, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 2, count: 1});
    const rule = rt.snapshot().document().sheets[sheetId].conditionalFormats![0];
    await commit(rt, {kind: "conditionalFormat.update", sheetId, ruleId: rule.id, definition: {ranges: rule.ranges, formulaAnchor: rule.formulaAnchor,
      condition: {type: "cellValue", operator: "between", value: {kind: "formula", formula: "=E2"}, value2: {kind: "formula", formula: "=B1"}}, format: {bold: true}}});
    const before = rt.snapshot(), exported = await serializeRuntimeXlsxWorkbook(before.document(), {calculationLimits: {maxCellReads}});
    const raw = await readXlsx(exported.bytes);
    expect(raw.workbook.sheets[0].conditionalFormats).toHaveLength(4);
    expect(exported.warnings).toEqual([]); expect(rt.snapshot()).toBe(before);
  } finally {rt.dispose();}
});

it.each([undefined, 200000])("X12 hashes 5000 bound one-cell runs within 20000 comparison edges (reads=%s)", async maxCellReads => {
  const rt = createWorkbookRuntime({rows: 6000, cols: 26}, () => {});
  try {
    const document = JSON.parse(JSON.stringify(rt.snapshot().document())), host = {id: sheetId, name: "Sheet1"};
    document.sheets[sheetId].conditionalFormats = [{id: "r", priority: 0, ranges: [area(0, 2, 4999)], formulaAnchor: {row: 0, col: 2},
      condition: {type: "formula", formula: "=C2>5"}, format: {bold: true}, formulaBindings: [{formula: "=C2>5",
        bindings: Array.from({length: 5000}, (_, row) => ({range: area(row, 2), basis: {formula: row < 500 ? `=$A$${row + 1}>0` : `=C${row + 2}>5`,
          anchor: {row, col: 2}, host, target: host}, transforms: []}))}]}];
    const loaded = native(document, maxCellReads);
    try {
      const before = loaded.snapshot();
      expect(before.serializationReadModel().ruleFormulaRuns({sheetId, ruleId: "r", family: "conditionalFormat", maxRuns: 5000})).toHaveLength(5000);
      // Each attempted merge charges one edge plus one per translated slot on
      // each side: 4499 merges * 3 = 13497. Pairwise search across the 500
      // distinct leading keys would exceed 2 million comparisons.
      const exported = await serializeRuntimeXlsxWorkbook(before.document(), {calculationLimits: {maxCellReads, maxDependencyEdges: 20000}});
      const rules = (await readXlsx(exported.bytes)).workbook.sheets[0].conditionalFormats!;
      expect(rules).toHaveLength(501);
      expect(rules[500].ranges).toHaveLength(4500);
      expect(rules[500].condition).toEqual({type: "formula", expression: "C502>5"});
      await expect(serializeRuntimeXlsxWorkbook(before.document(), {calculationLimits: {maxCellReads, maxDependencyEdges: 10000}}))
        .rejects.toThrow("Calculation limit exceeded: maxDependencyEdges");
      expect(loaded.snapshot()).toBe(before);
    } finally {loaded.dispose();}
  } finally {rt.dispose();}
});

const corpus = ([undefined, 200000] as const).flatMap(maxCellReads =>
  (["whole", "edge", "row", "multi", "splice", "move", "shift"] as const).flatMap(coverage =>
    (["formula", "cellValue"] as const).map(condition => ({maxCellReads, coverage, condition}))));
it.each(corpus)("X8 native/XLSX/native evaluation $coverage $condition (reads=$maxCellReads)", async ({coverage, condition, maxCellReads}) => {
  const rt = createWorkbookRuntime({rows: 100, cols: 26, calculationLimits: {maxCellReads}}, () => {});
  const ranges = coverage === "edge" ? [area(10, 2, 1048575)] : coverage === "row" ? [area(4, 0, 4, 16383)]
    : coverage === "multi" ? [area(5, 2, 1048575), area(0, 4, 3)] : [area(0, 2, 1048575)];
  const formula = coverage === "row" ? "=A5>B6" : "=C1>D2", operand = coverage === "row" ? "=B6" : "=D2";
  try {
    await commit(rt, {kind: "conditionalFormat.create", sheetId, definition: {ranges, formulaAnchor: {row: coverage === "row" ? 4 : 0, col: coverage === "row" ? 0 : 2},
      condition: condition === "formula" ? {type: "formula", formula} : {type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: operand}},
      format: {bold: true}}});
    await commit(rt, {kind: "dataValidation.create", sheetId, definition: {ranges, allowBlank: true, invalidBehavior: "reject",
      condition: condition === "formula" ? {kind: "customFormula", formula, formulaAnchor: {row: coverage === "row" ? 4 : 0, col: coverage === "row" ? 0 : 2}}
        : {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "formula", formula: operand}, formulaAnchor: {row: coverage === "row" ? 4 : 0, col: coverage === "row" ? 0 : 2}}}});
    if (coverage === "splice") await commit(rt, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 2, count: 1});
    if (coverage === "move") await commit(rt, {kind: "range.move", sourceSheetId: sheetId, sourceRange: area(0, 2, 4), targetSheetId: sheetId, targetStart: {row: 0, col: 4}});
    if (coverage === "shift") await commit(rt, {kind: "range.shiftCells", sheetId, range: area(4, 2), axis: "row", operation: "insert"});
    const saved = native(JSON.parse(JSON.stringify(rt.snapshot().document())), maxCellReads);
    try {
      const exported = await serializeRuntimeXlsxWorkbook(saved.snapshot().document(), {calculationLimits: {maxCellReads}});
      const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {calculationLimits: {maxCellReads}}), reopened = native(imported.document, maxCellReads);
      try {
        const rows = [...Array.from({length: 150}, (_, i) => i), 1048569, 1048570, 1048571, 1048572, 1048573, 1048574, 1048575];
        expect(rows).toHaveLength(157);
        const samples = rows.map(row => ({row, col: 2}));
        if (coverage === "move" || coverage === "multi") samples.push(...[0, 1, 2, 3, 4].map(row => ({row, col: 4})));
        expect(samples).toHaveLength(coverage === "move" || coverage === "multi" ? 162 : 157);
        const outputs = [];
        for (const runtime of [saved, reopened]) {
          const grown = await runtime.execute({kind: "sheet.ensureGrid", sheetId, rows: 150, cols: 26});
          expect(grown.status).toBe("committed");
          expect(runtime.snapshot().sheet(sheetId).rows).toBe(150);
          await commit(runtime, {kind: "sheet.ensureGrid", sheetId, rows: 1048576, cols: 26});
          // Source-only cells keep setup out of validation's candidate coverage.
          await commit(runtime, {kind: "cells.write", sheetId, writes: [...Array.from({length: 152}, (_, i) => i),
            1048569, 1048570, 1048571, 1048572, 1048573, 1048574, 1048575].flatMap(row => [3, 5].map(col => ({row, col, input: "6"})))});
          const results = [];
          for (const cell of samples) for (const input of ["9", "0"]) {
            const outcome = await runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input}]});
            const snapshot = runtime.snapshot();
            results.push({accepted: outcome.status !== "rejected", bold: snapshot.format(sheetId, cell).format?.bold ?? false,
              input: snapshot.cell(sheetId, cell)?.input ?? ""});
          }
          expect(results).toHaveLength(coverage === "move" || coverage === "multi" ? 324 : 314);
          if (coverage === "whole") expect(results.slice(0, 2)).toEqual([
            {accepted: true, bold: true, input: "9"}, {accepted: false, bold: true, input: "9"},
          ]);
          outputs.push(results);
        }
        expect(outputs).toHaveLength(2); expect(outputs[1]).toEqual(outputs[0]);
      } finally {reopened.dispose();}
    } finally {saved.dispose();}
  } finally {rt.dispose();}
}, 60000);

it("X5 refuses a same-key merge when rebasing both members would erase references", async () => {
  const rt = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    const document = JSON.parse(JSON.stringify(rt.snapshot().document())), host = {id: sheetId, name: "Sheet1"};
    const ranges = [area(0, 4), area(2, 2)];
    // User-authored out-of-domain references remain literal at zero offset.
    // Their hash is only a candidate: a diagonal union's C1 anchor would turn
    // both into #REF!, falsely appearing equal without the reverse proof.
    document.sheets[sheetId].conditionalFormats = [{id: "r", priority: 0, ranges, formulaAnchor: {row: 0, col: 4},
      condition: {type: "formula", formula: "=XFE1>5"}, format: {bold: true}, formulaBindings: [{formula: "=XFE1>5",
        bindings: ranges.map(range => ({range, basis: {formula: "=XFE1>5", anchor: range.start, host, target: host}, transforms: []}))}]}];
    const exported = await serializeRuntimeXlsxWorkbook(document), raw = await readXlsx(exported.bytes);
    expect(raw.workbook.sheets[0].conditionalFormats).toHaveLength(2);
    expect(raw.workbook.sheets[0].conditionalFormats!.map(r => [r.ranges, r.condition])).toEqual([
      [[area(0, 4)], {type: "formula", expression: "XFE1>5"}], [[area(2, 2)], {type: "formula", expression: "XFE1>5"}],
    ]);
  } finally {rt.dispose();}
});

it.each([undefined, 200000])("X1 counts only finite CF/DV axes toward grid growth (reads=%s)", async maxCellReads => {
  const cases = [
    {range: area(0, 30, 1048575), grid: [100, 31]},
    {range: area(199, 0, 199, 16383), grid: [200, 26]},
    {range: area(199, 30, 209, 31), grid: [210, 32]},
  ];
  expect(cases).toHaveLength(3);
  for (const family of ["CF", "DV"]) for (const {range, grid} of cases) {
    const rt = createWorkbookRuntime({rows: 250, cols: 40}, () => {});
    try {
      if (family === "CF") await commit(rt, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range], condition: {type: "formula", formula: "=1>0"}, format: {bold: true}}});
      else await commit(rt, {kind: "dataValidation.create", sheetId, definition: {ranges: [range], condition: {kind: "customFormula", formula: "=1>0", formulaAnchor: range.start}, allowBlank: true, invalidBehavior: "reject"}});
      const exported = await serializeRuntimeXlsxWorkbook(rt.snapshot().document(), {calculationLimits: {maxCellReads}});
      const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {calculationLimits: {maxCellReads}}), sheet = imported.document.sheets[sheetId];
      expect([sheet.gridRows, sheet.gridCols]).toEqual(grid);
      expect(family === "CF" ? sheet.conditionalFormats : sheet.dataValidationRules).toHaveLength(1);
    } finally {rt.dispose();}
  }
});
