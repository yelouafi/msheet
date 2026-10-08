import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("rewrites current-workbook-qualified names when the workbook is renamed", async () => {
  const f = fixture();
  try {
    await f.commit({kind: "workbook.setSettings", settings: {workbookName: "Book1"}});
    await f.write(0, 0, "5");
    await f.commit({kind: "name.setRange", name: "Rate", sheetId, start: {row: 0, col: 0}, scope: {kind: "workbook"}});
    await f.commit({kind: "name.setFormula", name: "DoubleRate", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=Book1!Rate*2"});
    for (const [row, input] of ["=Book1!Rate", "=Book1!Missing", "=Book1!A1", "=DoubleRate"].entries()) await f.write(row, 1, input);
    await f.commit({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 2}, end: {row: 0, col: 2}}],
      condition: {kind: "customFormula", formula: "=Book1!Rate>0", formulaAnchor: {row: 0, col: 2}}, allowBlank: true, invalidBehavior: "reject",
    }});
    await f.commit({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 3}, end: {row: 0, col: 3}}],
      condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "formula", formula: "=Book1!Rate"}}, allowBlank: true, invalidBehavior: "reject",
    }});
    await f.commit({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 3, col: 0}, end: {row: 3, col: 0}}], condition: {type: "formula", formula: "=Book1!Rate>0"}, format: {bgColor: "#dcfce7"},
    }});
    await f.write(0, 4, "Input"); await f.write(0, 5, "Derived"); await f.write(1, 4, "One");
    await f.commit({kind: "table.create", sheetId, start: {row: 0, col: 4}, end: {row: 1, col: 5}, name: "RatesTable"});
    const table = Object.values(f.runtime.snapshot().document().tables)[0];
    expect(table).toBeDefined();
    await f.commit({kind: "cells.edit", sheetId, row: 1, col: 5, input: "=Book1!Rate"});
    const document = JSON.parse(JSON.stringify(f.runtime.snapshot().document()));
    document.tables[table.id].columns[1].total = {function: "sum", customFormula: "=Book1!Rate"};
    f.replace(document);
    expect(f.value(0, 1)).toBe(5); expect(f.value(3, 1)).toBe(10);
    await f.commit({kind: "workbook.setSettings", settings: {workbookName: "Book2"}});
    expect(f.runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.input).toBe("=Book2!Rate");
    expect(f.runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.input).toBe("=Book1!Missing");
    expect(f.runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.input).toBe("=Book1!A1");
    expect(Object.values(f.runtime.snapshot().document().namedRanges).find(name => name.name === "DoubleRate")?.refersTo).toBe("=Book2!Rate*2");
    expect(f.value(0, 1)).toBe(5); expect(f.value(3, 1)).toBe(10);
    const sheet = f.runtime.snapshot().document().sheets[sheetId], rules = sheet.dataValidationRules ?? [];
    expect(rules.find(rule => rule.condition.kind === "customFormula")?.condition).toMatchObject({formula: "=Book2!Rate>0"});
    expect(rules.find(rule => rule.condition.kind === "number")?.condition).toMatchObject({operand: {kind: "formula", formula: "=Book2!Rate"}});
    expect(sheet.conditionalFormats?.[0]?.condition).toEqual({type: "formula", formula: "=Book2!Rate>0"});
    expect(f.runtime.snapshot().document().tables[table.id].columns[1]).toMatchObject({calculatedFormula: "=Book2!Rate", total: {customFormula: "=Book2!Rate"}});
  } finally {f.runtime.dispose();}
});

it("rejects a workbook rename that would collide with a worksheet qualifier", async () => {
  const f = fixture();
  try {
    await f.commit({kind: "workbook.setSettings", settings: {workbookName: "Book1"}});
    await f.write(0, 0, "5"); await f.write(1, 0, "7");
    await f.commit({kind: "name.setRange", name: "Rate", sheetId, start: {row: 0, col: 0}, scope: {kind: "workbook"}});
    await f.commit({kind: "name.setRange", name: "Rate", sheetId, start: {row: 1, col: 0}, scope: {kind: "worksheet", sheetId}});
    await f.write(0, 1, "=Book1!Rate");
    const before = f.runtime.snapshot();
    expect((await f.runtime.execute({kind: "workbook.setSettings", settings: {workbookName: " sheet1 "}})).status).toBe("rejected");
    expect(f.runtime.snapshot()).toBe(before);
    expect(f.runtime.snapshot().settings.workbookName).toBe("Book1");
    expect(f.runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.input).toBe("=Book1!Rate");
    expect(f.value(0, 1)).toBe(5);
  } finally {f.runtime.dispose();}
});

function fixture() {
  let runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  const load = (document: unknown) => {
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    return loaded.runtime;
  };
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error(JSON.stringify(result));
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = load(JSON.parse(JSON.stringify(after)));
    try {expect(loaded.snapshot().document()).toEqual(after); compareCells(loaded, runtime);} finally {loaded.dispose();}
  }
  return {get runtime() {return runtime;}, commit,
    write: (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]}),
    value: (row: number, col: number) => {
      const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
      return value && typeof value === "object" && value.kind === "number" ? value.value : value;
    },
    replace: (document: unknown) => {const replacement = load(document); runtime.dispose(); runtime = replacement;},
  };
}
function compareCells(left: WorkbookRuntime, right: WorkbookRuntime) {
  for (let row = 0; row < 4; row++) for (let col = 0; col < 6; col++) expect(left.snapshot().cell(sheetId, {row, col})).toEqual(right.snapshot().cell(sheetId, {row, col}));
}
