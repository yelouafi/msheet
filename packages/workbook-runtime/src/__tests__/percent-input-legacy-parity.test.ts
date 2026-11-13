import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {formatCellDisplayValue} from "@msheet/formula/display-format";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

const sheetId = "sheet-1";
const write = (input: string, col = 0): WorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row: 0, col, input}]});

it("parses percent literals into fractional values and infers fixed percent formatting", async () => {
  await checkCommands([write("20%"), write("20.5%", 1)], runtime => {
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toMatchObject({value: {kind: "number", value: 0.2}, format: {displayFormat: "0%", displayFormatSource: "auto"}});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})).toMatchObject({value: {kind: "number", value: 0.205}, format: {displayFormat: "0.0%", displayFormatSource: "auto"}});
  });
});

it("clears auto-inferred percent formatting when later edits are not percents", async () => {
  await checkCommands([write("20%"), write("20")], runtime => {
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 20});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format).toBeUndefined();
  });
});

it("preserves explicit display formats when percent text is parsed as a number", async () => {
  await checkCommands([{kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: "0.00%"}}]}, write("20%")], runtime => {
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 0.2});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format).toEqual({displayFormat: "0.00%"});
  });
});

async function checkCommands(commands: WorkbookCommand[], check: (runtime: ReturnType<typeof createWorkbookRuntime>) => void) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    for (const command of commands) {
      const before = runtime.snapshot().document(), result = await runtime.execute(command);
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected percent edit");
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    }
    check(runtime);
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected percent reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(document); check(loaded.runtime);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
}

it.each(['en-US', 'fr-FR'])('matches Excel percent equality and COUNTIF criteria in %s', async locale => {
  // Mac Excel 16, Range.Formula probe 2026-11-13: typed 56.7%,
  // =A1=0.567 is TRUE, but =COUNTIF(A1,"56.7%") is 0. Keep criteria coercion.
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    settings: {locale, decimalSeparator: locale === 'fr-FR' ? ',' : '.'}}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: 'cells.write', sheetId, writes: [
      {row: 0, col: 0, input: locale === 'fr-FR' ? '56,7%' : '56.7%'},
      {row: 0, col: 1, input: '=A1=0.567', formulaMode: 'canonical'},
      {row: 0, col: 2, input: locale === 'fr-FR' ? '=COUNTIF(A1;"56,7%")' : '=COUNTIF(A1,"56.7%")'},
    ]})).status).toBe('committed');
    expect(runtime.snapshot().cells(sheetId, {start: {row: 0, col: 0}, end: {row: 0, col: 2}}).map(c => c.cell.value))
      .toEqual([{kind: 'number', value: 0.567}, true, {kind: 'number', value: 0}]);
  } finally {runtime.dispose();}
});

it.each(['en-US', 'fr-FR'])('percent edits preserve existing formats and infer only for General in %s', async locale => {
  const runtime = createWorkbookRuntime({settings: {locale, decimalSeparator: locale === 'fr-FR' ? ',' : '.'}}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: 'cells.write', sheetId, writes: [{row: 0, col: 0, input: locale === 'fr-FR' ? '1,50%' : '1.50%'}]})).status).toBe('committed');
    expect((await runtime.execute({kind: 'cells.format', sheetId, writes: [
      {row: 0, col: 1, format: {displayFormat: 'm/d/yyyy'}},
      {row: 0, col: 3, format: {displayFormat: 'General'}},
    ]})).status).toBe('committed');
    const before = runtime.snapshot();
    const result = await runtime.execute({kind: 'cells.write', sheetId, writes: [
      {row: 0, col: 0, input: locale === 'fr-FR' ? '2,345%' : '2.345%'},
      ...[1, 2, 3].map(col => ({row: 0, col, input: '50%'})),
    ]});
    expect(result.status).toBe('committed');
    if (result.status !== 'committed') throw Error('Expected percent edits');
    const after = runtime.snapshot();
    const cells = after.cells(sheetId, {start: {row: 0, col: 0}, end: {row: 0, col: 3}});
    expect(cells).toHaveLength(4);
    expect(cells.map(c => c.cell.value)).toEqual([{kind: 'number', value: 0.02345}, {kind: 'number', value: 0.5}, {kind: 'number', value: 0.5}, {kind: 'number', value: 0.5}]);
    expect(cells.map(c => c.cell.format)).toEqual([{displayFormat: '0.00%', displayFormatSource: 'auto'},
      {displayFormat: 'm/d/yyyy'}, {displayFormat: '0%', displayFormatSource: 'auto'}, {displayFormat: '0%', displayFormatSource: 'auto'}]);
    const {input, value, format, source} = cells[0].cell;
    expect(formatCellDisplayValue({input, value, format, source}, locale)).toBe(locale === 'fr-FR' ? '2,35%' : '2.35%');
    await runtime.restore(result.commit.history, 'undo');
    expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, 'redo');
    expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});

it.each(['en-US', 'fr-FR'])('publishes extreme percent inputs without throwing in %s', async locale => {
  const runtime = createWorkbookRuntime({settings: {locale, decimalSeparator: locale === 'fr-FR' ? ',' : '.'}}, error => {throw error;});
  try {
    const result = await runtime.execute({kind: 'cells.write', sheetId, writes: ['1e309%', '-1e309%', locale === 'fr-FR' ? '1,7e308%' : '1.7e308%'].map((input, col) => ({row: 0, col, input}))});
    expect(result.status).toBe('committed');
    expect(runtime.snapshot().cells(sheetId, {start: {row: 0, col: 0}, end: {row: 0, col: 2}}).map(c => c.cell.value))
      .toEqual(['1e309%', '-1e309%', {kind: 'number', value: 1.7e306}]);
    expect([0, 1, 2].map(col => runtime.snapshot().cellEditorInput(sheetId, {row: 0, col})))
      .toEqual(['1e309%', '-1e309%', locale === 'fr-FR' ? '1,7e308%' : '1.7e308%']);
  } finally {runtime.dispose();}
});
