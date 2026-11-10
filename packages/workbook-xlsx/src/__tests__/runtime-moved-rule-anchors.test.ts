import {expect, it} from "vitest";
import type {CellRange} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime, type WorkbookSnapshot} from "@msheet/workbook-runtime";
import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {readXlsx, writeXlsx} from "@msheet/xlsx";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

const sheetId = "sheet-1";
const area = (row: number, col: number, endRow = row): CellRange => ({start: {row, col}, end: {row: endRow, col}});
async function commit(rt: WorkbookRuntime, command: WorkbookCommand) {
  const result = await rt.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result;
}
async function native(document: ReturnType<WorkbookSnapshot["document"]>) {
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  return loaded.runtime;
}
async function fixture(rules: string) {
  const bytes = await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}],
    differentialStyles: [{font: {bold: true}}], sheets: [{name: "Sheet1", visibility: "visible", showGridlines: true,
      frozenRows: 0, frozenColumns: 0, columns: [], rows: [], merges: [], cells: []}]});
  const archive = await readOoxmlArchive(bytes), parts = new Map(archive.parts), path = "xl/worksheets/sheet1.xml";
  const xml = new TextDecoder().decode(parts.get(path)).replace("</worksheet>", rules + "</worksheet>");
  parts.set(path, new TextEncoder().encode(xml));
  return writeOoxmlArchive(createOoxmlPackage(parts));
}

it("P1 imports CF sqref using its bounding-box C1 anchor outside coverage", async () => {
  const bytes = await fixture('<conditionalFormatting sqref="C6:C1048576 E1:E4"><cfRule type="expression" dxfId="0" priority="1"><formula>C2&gt;5</formula></cfRule></conditionalFormatting>'
    + '<conditionalFormatting sqref="E5"><cfRule type="expression" dxfId="0" priority="2"><formula>C6&gt;5</formula></cfRule></conditionalFormatting>');
  const parsed = await parseRuntimeXlsxWorkbook(bytes), rt = await native(parsed.document);
  try {
    const rules = rt.snapshot().document().sheets[sheetId].conditionalFormats!;
    expect(rules).toHaveLength(2); expect(rules[0].formulaAnchor).toEqual({row: 0, col: 2});
    await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 1, col: 4, input: "9"}, {row: 6, col: 2, input: "9"}, {row: 5, col: 2, input: "0"}]});
    expect([rt.snapshot().format(sheetId, {row: 0, col: 4}).format?.bold, rt.snapshot().format(sheetId, {row: 5, col: 2}).format?.bold,
      rt.snapshot().format(sheetId, {row: 4, col: 4}).format?.bold]).toEqual([true, true, undefined]);
  } finally {rt.dispose();}
});

it("P5 imports custom DV sqref using its bounding-box C1 anchor outside coverage", async () => {
  const bytes = await fixture('<dataValidations count="2"><dataValidation type="custom" allowBlank="0" showErrorMessage="1" errorStyle="warning" sqref="C6:C1048576 E1:E4"><formula1>C2&gt;0</formula1></dataValidation>'
    + '<dataValidation type="custom" allowBlank="0" showErrorMessage="1" errorStyle="warning" sqref="E5"><formula1>C6&gt;0</formula1></dataValidation></dataValidations>');
  const parsed = await parseRuntimeXlsxWorkbook(bytes), rt = await native(parsed.document);
  try {
    const rules = rt.snapshot().document().sheets[sheetId].dataValidationRules!;
    expect(rules).toHaveLength(2); expect(rules[0].condition).toEqual({kind: "customFormula", formula: "=C2>0", formulaAnchor: {row: 0, col: 2}});
    await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 1, col: 4, input: "-1"}, {row: 6, col: 2, input: "1"}]});
    const first = await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "1"}]});
    expect(first.validation).toHaveLength(1); expect(first.validation).toMatchObject([{row: 0, col: 4, constraint: "customFormula", behavior: "warn"}]);
    const second = await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 5, col: 2, input: "-1"}]});
    expect(second.validation).toBeUndefined();
    const last = await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 4, col: 4, input: "1"}]});
    expect(last.validation).toHaveLength(1);
  } finally {rt.dispose();}
});

it.each(["M1", "M2", "M8", "M8-C"] as const)("%s native to XLSX to native preserves evaluation with literal bbox formulas", async name => {
  const rt = createWorkbookRuntime({rows: 100, cols: 10}, () => {}), dv = name.startsWith("M8"), col = name === "M8" ? 3 : 2, dest = col + 2;
  try {
    if (dv) await commit(rt, {kind: "dataValidation.create", sheetId, definition: {ranges: [area(0, col, 1048575)],
      condition: {kind: "customFormula", formula: name === "M8" ? "=D2>0" : "=C2>0", formulaAnchor: {row: 0, col}}, allowBlank: false, invalidBehavior: "warn"}});
    else await commit(rt, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(0, col, 1048575)],
      condition: {type: "formula", formula: name === "M2" ? "=C1>5" : "=C2>5"}, format: {bold: true}}});
    await commit(rt, {kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange: area(0, col, 4), targetStart: {row: 0, col: dest}});
    await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 0, col: dest, input: "9"}, {row: 1, col: dest, input: "9"},
      {row: 4, col: dest, input: "0"}, {row: 5, col, input: dv ? "-1" : "9"}, {row: 6, col, input: dv ? "1" : "0"}]});
    const saved = await native(rt.snapshot().document());
    try {
      const exported = await serializeRuntimeXlsxWorkbook(saved.snapshot().document()), decoded = await readXlsx(exported.bytes);
      expect(exported.warnings).toEqual([]); expect(decoded.workbook.sheets).toHaveLength(1);
      if (dv) {
        const rules = decoded.workbook.sheets[0].dataValidations!;
        expect(rules).toHaveLength(2);
        expect(rules.map(r => [r.ranges, r.formula1])).toEqual(name === "M8" ? [
          [[area(0, 5, 3), area(5, 3, 1048575)], "D2>0"], [[area(4, 5)], "D6>0"],
        ] : [[[area(0, 4, 3), area(5, 2, 1048575)], "C2>0"], [[area(4, 4)], "C6>0"]]);
      } else {
        const rules = decoded.workbook.sheets[0].conditionalFormats!;
        expect(rules).toHaveLength(name === "M2" ? 1 : 2);
        expect(rules.map(r => [r.ranges, r.condition])).toEqual(name === "M2"
          ? [[[area(0, 4, 4), area(5, 2, 1048575)], {type: "formula", expression: "C1>5"}]]
          : [[[area(0, 4, 3), area(5, 2, 1048575)], {type: "formula", expression: "C2>5"}], [[area(4, 4)], {type: "formula", expression: "C6>5"}]]);
      }
      const parsed = await parseRuntimeXlsxWorkbook(exported.bytes), loaded = await native(parsed.document);
      try {
        if (dv) for (const runtime of [saved, loaded]) {
          const valid = await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: dest, input: "3"}]});
          expect(valid.validation).toBeUndefined();
          const invalid = await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 4, col: dest, input: "3"}]});
          expect(invalid.validation).toHaveLength(1); expect(invalid.validation).toMatchObject([{row: 4, col: dest, constraint: "customFormula", behavior: "warn"}]);
          const tail = await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 5, col, input: "-2"}]});
          expect(tail.validation).toBeUndefined();
        }
        else for (const runtime of [saved, loaded]) {
          expect([runtime.snapshot().format(sheetId, {row: 0, col: dest}).format?.bold,
            runtime.snapshot().format(sheetId, {row: 4, col: dest}).format?.bold,
            runtime.snapshot().format(sheetId, {row: 5, col}).format?.bold]).toEqual(name === "M2" ? [true, undefined, true] : [true, true, undefined]);
        }
      } finally {loaded.dispose();}
    } finally {saved.dispose();}
  } finally {rt.dispose();}
});

it.each(["customFormula", "number"] as const)("warns when %s DV cannot reversibly rebase to the bounding-box anchor", async kind => {
  const rt = createWorkbookRuntime({rows: 100, cols: 10}, () => {});
  try {
    const condition = kind === "customFormula"
      ? {kind, formula: "=B1>0", formulaAnchor: {row: 0, col: 4}}
      : {kind, mode: "decimal" as const, operator: "between" as const, operand: {kind: "formula" as const, formula: "=E1"},
        operand2: {kind: "formula" as const, formula: "=B1"}, formulaAnchor: {row: 0, col: 4}};
    await commit(rt, {kind: "dataValidation.create", sheetId, definition: {ranges: [area(0, 4, 3), area(5, 2, 99)], condition,
      allowBlank: false, invalidBehavior: "warn"}});
    const before = rt.snapshot(), exported = await serializeRuntimeXlsxWorkbook(before.document()), decoded = await readXlsx(exported.bytes);
    expect(exported.warnings).toEqual([{code: "data-validation", sheetName: "Sheet1",
      message: "Data-validation formulas lose references when rebased to the XLSX bounding-box anchor; caller-specific results may change. Save as .msheet to preserve these references."}]);
    expect(decoded.workbook.sheets).toHaveLength(1); expect(decoded.workbook.sheets[0].dataValidations).toHaveLength(1);
    expect(decoded.workbook.sheets[0].dataValidations![0]).toMatchObject(kind === "customFormula" ? {formula1: "#REF!>0"} : {formula1: "C1", formula2: "#REF!"});
    expect(rt.snapshot()).toBe(before);
  } finally {rt.dispose();}
});

it("imports numeric DV formula operands at the bounding-box anchor", async () => {
  const bytes = await fixture('<dataValidations count="1"><dataValidation type="decimal" operator="between" allowBlank="0" showErrorMessage="1" errorStyle="warning" sqref="C6:C100 E1:E4"><formula1>C2</formula1><formula2>C3</formula2></dataValidation></dataValidations>');
  const parsed = await parseRuntimeXlsxWorkbook(bytes), rt = await native(parsed.document);
  try {
    const rules = rt.snapshot().document().sheets[sheetId].dataValidationRules!;
    expect(rules).toHaveLength(1); expect(rules[0].condition).toEqual({kind: "number", mode: "decimal", operator: "between",
      operand: {kind: "formula", formula: "=C2"}, operand2: {kind: "formula", formula: "=C3"}, formulaAnchor: {row: 0, col: 2}});
    await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 1, col: 4, input: "2"}, {row: 2, col: 4, input: "4"}]});
    expect((await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "3"}]})).validation).toBeUndefined();
    expect((await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "5"}]})).validation).toHaveLength(1);
  } finally {rt.dispose();}
});
