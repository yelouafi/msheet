import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1", coord = {row: 0, col: 0};
const range = {start: coord, end: {row: 3, col: 0}};
it.each(["en-US", "fr-FR"])("former dates under General autofill as numbers in %s", async locale => {
  const r = createWorkbookRuntime({settings: {locale}}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "2024-01-02"}, {row: 1, col: 0, input: "2024-01-03"}]});
    await r.execute({kind: "cells.format", sheetId, writes: [0, 1].map(row => ({row, col: 0, format: {displayFormat: "General"}}))});
    expect((await r.execute({kind: "range.autofill", sheetId, source: {start: coord, end: {row: 1, col: 0}}, target: {row: 3, col: 0}})).status).toBe("committed");
    const cells = r.snapshot().cells(sheetId, range); expect(cells).toHaveLength(4);
    expect(cells.map(c => c.cell.value)).toEqual([{kind: "number", value: 45293}, {kind: "number", value: 45294}, {kind: "number", value: 45295}, {kind: "number", value: 45296}]);
    expect(cells.slice(2).map(c => ({input: c.cell.input, source: c.cell.source, format: c.cell.format}))).toEqual([
      {input: "45295", source: {kind: "temporal", temporalKind: "date"}, format: {displayFormat: "General"}},
      {input: "45296", source: {kind: "temporal", temporalKind: "date"}, format: {displayFormat: "General"}},
    ]);
  } finally {r.dispose();}
});
it("calendar Fill Series uses the current format, including inherited number-source dates", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "2024-01-02"}]});
    await r.execute({kind: "cells.clearFormatting", sheetId, ranges: [{start: coord, end: coord}]});
    const before = r.snapshot();
    const fill = {kind: "range.fill" as const, sheetId, range, options: {kind: "series" as const, direction: "down" as const, seriesType: "date" as const, step: 1}};
    expect((await r.execute(fill)).status).toBe("unchanged");
    expect(r.snapshot()).toBe(before);
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "45293"}]});
    await r.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: coord, end: {row: 1048575, col: 0}}], format: {displayFormat: "m/d/yy"}});
    expect((await r.execute(fill)).status).toBe("committed");
    const cells = r.snapshot().cells(sheetId, range); expect(cells).toHaveLength(4);
    expect(cells.map(c => c.cell.value)).toEqual([{kind: "number", value: 45293}, {kind: "number", value: 45294}, {kind: "number", value: 45295}, {kind: "number", value: 45296}]);
    expect(cells.slice(1).map(c => c.cell.source)).toEqual([{kind: "number", fractionDigits: 0, isPercent: false}, {kind: "number", fractionDigits: 0, isPercent: false}, {kind: "number", fractionDigits: 0, isPercent: false}]);
  } finally {r.dispose();}
});

it.each([
  {name: "date", inputs: ["45293.25", "45294.25"], displayFormat: "m/d/yy", values: [45293.25, 45294.25, 45295.25, 45296.25]},
  {name: "time", inputs: ["1.25", "1.5"], displayFormat: "h:mm", values: [1.25, 1.5, 1.75, 2]},
  {name: "typed date", inputs: ["2024-01-02", "2024-01-03"], displayFormat: "m/d/yy", values: [45293, 45294, 45295, 45296]},
  {name: "typed date-time", inputs: ["2024-01-02 06:00", "2024-01-03 06:00"], displayFormat: "m/d/yy h:mm", values: [45293.25, 45294.25, 45295.25, 45296.25]},
  {name: "typed date-time with date-only presentation", inputs: ["2024-01-02 06:00", "2024-01-03 06:00"], displayFormat: "m/d/yy", values: [45293.25, 45294.25, 45295.25, 45296.25]},
])("autofill preserves exact $name serials and history with explicit and column formats", async ({inputs, displayFormat, values}) => {
  for (const inherited of [false, true]) {
    const r = createWorkbookRuntime({}, error => {throw error;});
    try {
      expect((await r.execute({kind: "cells.write", sheetId, writes: inputs.map((input, row) => ({row, col: 0, input}))})).status).toBe("committed");
      if (inherited) {
        expect((await r.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: coord, end: {row: 1048575, col: 0}}], format: {displayFormat}})).status).toBe("committed");
      } else {
        await r.execute({kind: "cells.format", sheetId, writes: [0, 1].map(row => ({row, col: 0, format: {displayFormat}}))});
      }
      if (!inputs[0].startsWith("2024")) expect(r.snapshot().cell(sheetId, coord)?.source).toMatchObject({kind: "number"});
      if (inherited && !inputs[0].startsWith("2024")) expect(r.snapshot().cell(sheetId, coord)?.format).toBeUndefined();
      const before = r.snapshot().document();
      const outcome = await r.execute({kind: "range.autofill", sheetId, source: {start: coord, end: {row: 1, col: 0}}, target: {row: 3, col: 0}});
      expect(outcome.status).toBe("committed");
      if (outcome.status !== "committed") throw Error("Expected autofill commit");
      const cells = r.snapshot().cells(sheetId, range);
      expect(cells).toHaveLength(4);
      expect(cells.map(c => c.cell.value)).toEqual(values.map(value => ({kind: "number", value})));
      const seedSource = inputs[0].includes("06:00") ? {kind: "temporal", temporalKind: "date-time"}
        : inputs[0].startsWith("2024") ? {kind: "temporal", temporalKind: "date"}
        : {kind: "number", fractionDigits: 2, isPercent: false};
      expect(cells.slice(2).map(c => c.cell.source)).toEqual([seedSource, seedSource.kind === "number"
        ? {kind: "number", fractionDigits: displayFormat === "h:mm" ? 0 : 2, isPercent: false} : seedSource]);
      expect([2, 3].map(row => r.snapshot().format(sheetId, {row, col: 0}).format?.displayFormat)).toEqual([displayFormat, displayFormat]);
      const after = r.snapshot().document();
      expect((await r.restore(outcome.commit.history, "undo")).status).toBe("committed");
      expect(r.snapshot().document()).toEqual(before);
      expect((await r.restore(outcome.commit.history, "redo")).status).toBe("committed");
      expect(r.snapshot().document()).toEqual(after);
      expect(r.snapshot().cells(sheetId, range)).toEqual(cells);
    } finally {r.dispose();}
  }
});

it.each([
  {seriesType: "date" as const, input: "45293.25", displayFormat: "m/d/yy", values: [45293.25, 45294.25, 45295.25, 45296.25]},
  {seriesType: "date" as const, input: "2024-01-02 06:00", displayFormat: "m/d/yy h:mm", values: [45293.25, 45294.25, 45295.25, 45296.25]},
  {seriesType: "date" as const, input: "2024-01-02", displayFormat: "m/d/yy", values: [45293, 45294, 45295, 45296]},
  {seriesType: "weekday" as const, input: "45296.25", displayFormat: "m/d/yy", values: [45296.25, 45299.25, 45300.25, 45301.25]},
  {seriesType: "month" as const, input: "45322.25", displayFormat: "m/d/yy", values: [45322.25, 45351.25, 45382.25, 45412.25]},
  {seriesType: "number" as const, input: "1.25", displayFormat: "h:mm", step: 0.25, values: [1.25, 1.5, 1.75, 2]},
])("Fill Series preserves exact $seriesType serials from $input and history", async ({seriesType, input, displayFormat, values, ...options}) => {
  for (const inherited of [false, true]) {
    const r = createWorkbookRuntime({}, error => {throw error;});
    try {
      await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input}]});
      if (inherited) await r.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: coord, end: {row: 1048575, col: 0}}], format: {displayFormat}});
      else await r.execute({kind: "cells.format", sheetId, writes: [{...coord, format: {displayFormat}}]});
      const before = r.snapshot().document();
      const outcome = await r.execute({kind: "range.fill", sheetId, range, options: {kind: "series", direction: "down", seriesType, step: options.step ?? 1}});
      expect(outcome.status).toBe("committed");
      if (outcome.status !== "committed") throw Error("Expected series commit");
      const cells = r.snapshot().cells(sheetId, range);
      expect(cells).toHaveLength(4);
      expect(cells.map(c => c.cell.value)).toEqual(values.map(value => ({kind: "number", value})));
      expect([1, 2, 3].map(row => r.snapshot().format(sheetId, {row, col: 0}).format?.displayFormat)).toEqual([displayFormat, displayFormat, displayFormat]);
      const after = r.snapshot().document();
      expect((await r.restore(outcome.commit.history, "undo")).status).toBe("committed");
      expect(r.snapshot().document()).toEqual(before);
      expect((await r.restore(outcome.commit.history, "redo")).status).toBe("committed");
      expect(r.snapshot().document()).toEqual(after);
      expect(r.snapshot().cells(sheetId, range)).toEqual(cells);
    } finally {r.dispose();}
  }
});

it.each(["row", "column"] as const)("autofill inherits %s date formats and explicit General masks them", async axis => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "45293"}, {row: 1, col: 0, input: "45294"}]});
    const axisRange = axis === "column" ? {start: coord, end: {row: 1048575, col: 0}} : {start: coord, end: {row: 3, col: 16383}};
    await r.execute({kind: "cells.formatRanges", sheetId, ranges: [axisRange], format: {displayFormat: "m/d/yy"}});
    expect([0, 1].map(row => r.snapshot().cell(sheetId, {row, col: 0})?.format)).toEqual([undefined, undefined]);
    const fill = {kind: "range.autofill" as const, sheetId, source: {start: coord, end: {row: 1, col: 0}}, target: {row: 3, col: 0}};
    const outcome = await r.execute(fill);
    expect(outcome.status).toBe("committed");
    if (outcome.status !== "committed") throw Error("Expected autofill commit");
    let cells = r.snapshot().cells(sheetId, range); expect(cells).toHaveLength(4);
    expect(cells.slice(2).map(c => ({value: c.cell.value, source: c.cell.source}))).toEqual([
      {value: {kind: "number", value: 45295}, source: {kind: "number", fractionDigits: 0, isPercent: false}},
      {value: {kind: "number", value: 45296}, source: {kind: "number", fractionDigits: 0, isPercent: false}},
    ]);
    await r.restore(outcome.commit.history, "undo");
    await r.execute({kind: "cells.format", sheetId, writes: [0, 1].map(row => ({row, col: 0, format: {displayFormat: "General"}}))});
    expect((await r.execute(fill)).status).toBe("committed");
    cells = r.snapshot().cells(sheetId, range); expect(cells).toHaveLength(4);
    expect(cells.slice(2).map(c => ({value: c.cell.value, source: c.cell.source, format: c.cell.format}))).toEqual([
      {value: {kind: "number", value: 45295}, source: {kind: "number", fractionDigits: 0, isPercent: false}, format: {displayFormat: "General"}},
      {value: {kind: "number", value: 45296}, source: {kind: "number", fractionDigits: 0, isPercent: false}, format: {displayFormat: "General"}},
    ]);
  } finally {r.dispose();}
});

it.each([
  {step: 1e20, input: "1e20", value: 1e20},
  {step: 1e-7, input: "1e-7", value: 1e-7},
])("Fill Series publishes canonical numeric input for step $step", async ({step, input, value}) => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "0"}]});
    expect((await r.execute({kind: "range.fill", sheetId, range: {start: coord, end: {row: 1, col: 0}},
      options: {kind: "series", direction: "down", seriesType: "number", step}})).status).toBe("committed");
    const cells = r.snapshot().cells(sheetId, {start: coord, end: {row: 1, col: 0}});
    expect(cells).toHaveLength(2);
    expect(cells[1].cell).toMatchObject({input, value: {kind: "number", value}});
  } finally {r.dispose();}
});

it.each(["compact", "outline"] as const)("pivot source capture merges %s generated members over column date formats", async reportLayout => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "Serial"}, {row: 1, col: 0, input: "45293"}]});
    await r.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 0, col: 3}, end: {row: 1048575, col: 3}}], format: {displayFormat: "m/d/yy"}});
    const definition = {rowFieldIds: ["date"], columnFieldIds: [], filters: [],
      measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count" as const}]};
    expect((await r.execute({kind: "pivot.create", name: "Pivot A", sheetId, anchor: {row: 5, col: 3},
      source: {kind: "range", sheetId, range: {start: coord, end: {row: 1, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"},
      definition: {...definition, reportLayout},
    })).status).toBe("committed");
    expect(r.snapshot().pivotEditor("pivot-1")?.retained?.fields).toEqual([{id: "date", name: "Serial", sourceColumn: 0, kind: "number"}]);
    expect(r.snapshot().cell(sheetId, {row: 6, col: 3})?.format).toEqual(reportLayout === "compact" ? {indent: 0} : undefined);
    expect(r.snapshot().format(sheetId, {row: 6, col: 3}).format?.displayFormat).toBe("m/d/yy");
    expect((await r.execute({kind: "pivot.create", name: "Pivot B", sheetId, anchor: {row: 10, col: 6},
      source: {kind: "range", sheetId, range: {start: {row: 5, col: 3}, end: {row: 6, col: 3}}, fieldIds: ["date"], refreshPolicy: "manual"}, definition,
    })).status).toBe("committed");
    const fields = r.snapshot().pivotEditor("pivot-2")?.retained?.fields;
    expect(fields).toHaveLength(1);
    expect(fields?.[0]).toMatchObject({id: "date", sourceColumn: 3, kind: "date", displayFormat: "m/d/yy"});
    const cells = r.snapshot().cells(sheetId, {start: {row: 10, col: 6}, end: {row: 12, col: 7}});
    expect(cells).toHaveLength(6);
    expect(r.snapshot().cell(sheetId, {row: 11, col: 6})).toMatchObject({value: {kind: "number", value: 45293}, format: {displayFormat: "m/d/yy"}});
  } finally {r.dispose();}
});


it("Fill Series Date merges compact pivot indentation over the inherited column format", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "Serial"}, {row: 1, col: 0, input: "45293"}]});
    await r.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 0, col: 3}, end: {row: 1048575, col: 3}}], format: {displayFormat: "m/d/yy"}});
    expect((await r.execute({kind: "pivot.create", name: "Compact", sheetId, anchor: {row: 5, col: 3},
      source: {kind: "range", sheetId, range: {start: coord, end: {row: 1, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["date"], columnFieldIds: [], filters: [], reportLayout: "compact",
        measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count"}]},
    })).status).toBe("committed");
    expect(r.snapshot().cell(sheetId, {row: 6, col: 3})?.format).toEqual({indent: 0});
    expect((await r.execute({kind: "range.fill", sheetId, range: {start: {row: 6, col: 1}, end: {row: 6, col: 3}},
      options: {kind: "series", direction: "left", seriesType: "date", step: 1}})).status).toBe("committed");
    const cells = r.snapshot().cells(sheetId, {start: {row: 6, col: 1}, end: {row: 6, col: 3}});
    expect(cells).toHaveLength(3);
    expect(cells.map(c => c.cell.value)).toEqual([{kind: "number", value: 45295}, {kind: "number", value: 45294}, {kind: "number", value: 45293}]);
    expect([1, 2].map(col => r.snapshot().format(sheetId, {row: 6, col}).format?.displayFormat)).toEqual(["m/d/yy", "m/d/yy"]);
  } finally {r.dispose();}
});

it("pivot capture keeps explicit General over a column date format", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "Serial"}, {row: 1, col: 0, input: "45293"}]});
    await r.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: coord, end: {row: 1048575, col: 0}}], format: {displayFormat: "m/d/yy"}});
    await r.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {displayFormat: "General"}}]});
    expect((await r.execute({kind: "pivot.create", name: "Numbers", sheetId, anchor: {row: 5, col: 3},
      source: {kind: "range", sheetId, range: {start: coord, end: {row: 1, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["date"], columnFieldIds: [], filters: [], measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count"}]},
    })).status).toBe("committed");
    expect(r.snapshot().pivotEditor("pivot-1")?.retained?.fields).toEqual([{id: "date", name: "Serial", sourceColumn: 0, kind: "number", displayFormat: "General"}]);
    const before = r.snapshot();
    expect((await r.execute({kind: "range.fill", sheetId, range: {start: {row: 1, col: 0}, end: {row: 3, col: 0}}, options: {kind: "series", direction: "down", seriesType: "date", step: 1}})).status).toBe("unchanged");
    expect(r.snapshot()).toBe(before);
  } finally {r.dispose();}
});

it.each([{displayFormat: "yyyy-mm-dd", kind: "date"}, {displayFormat: "General", kind: "number"}])("pivot-of-pivot capture retains generated $displayFormat over a column date format", async ({displayFormat, kind}) => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "Date"}, {row: 1, col: 0, input: "2024-01-02"}]});
    await r.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {displayFormat}}]});
    await r.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 0, col: 3}, end: {row: 1048575, col: 3}}], format: {displayFormat: "m/d/yy"}});
    const definition = {rowFieldIds: ["date"], columnFieldIds: [], filters: [], measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count" as const}]};
    expect((await r.execute({kind: "pivot.create", name: "A", sheetId, anchor: {row: 5, col: 3},
      source: {kind: "range", sheetId, range: {start: coord, end: {row: 1, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"}, definition,
    })).status).toBe("committed");
    expect(r.snapshot().cell(sheetId, {row: 6, col: 3})?.format).toEqual({displayFormat});
    expect((await r.execute({kind: "pivot.create", name: "B", sheetId, anchor: {row: 10, col: 6},
      source: {kind: "range", sheetId, range: {start: {row: 5, col: 3}, end: {row: 6, col: 3}}, fieldIds: ["date"], refreshPolicy: "manual"}, definition,
    })).status).toBe("committed");
    expect(r.snapshot().pivotEditor("pivot-2")?.retained?.fields).toEqual([{id: "date", name: "Date", sourceColumn: 3, kind, displayFormat}]);
    const cells = r.snapshot().cells(sheetId, {start: {row: 10, col: 6}, end: {row: 12, col: 7}});
    expect(cells).toHaveLength(6);
    expect(r.snapshot().format(sheetId, {row: 11, col: 6}).format?.displayFormat).toBe(displayFormat);
  } finally {r.dispose();}
});

it.each([
  {mode: "wholeNumber" as const, inputs: ["45293", "45294"], values: [45293, 45294, 45295, 45296]},
  {mode: "decimal" as const, inputs: ["45293.25", "45294.25"], values: [45293.25, 45294.25, 45295.25, 45296.25]},
])("number seeds under date formats retain number provenance and pass $mode validation", async ({mode, inputs, values}) => {
  for (const operation of ["autofill", "series"] as const) {
    const r = createWorkbookRuntime({}, error => {throw error;});
    try {
      await r.execute({kind: "cells.write", sheetId, writes: inputs.map((input, row) => ({row, col: 0, input}))});
      await r.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: coord, end: {row: 1048575, col: 0}}], format: {displayFormat: "m/d/yy"}});
      expect((await r.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range], allowBlank: true, invalidBehavior: "reject",
        condition: {kind: "number", mode, operator: "between", operand: {kind: "literal", value: 45290}, operand2: {kind: "literal", value: 45300}}},
      })).status).toBe("committed");
      const outcome = await r.execute(operation === "autofill" ? {kind: "range.autofill", sheetId, source: {start: coord, end: {row: 1, col: 0}}, target: {row: 3, col: 0}}
        : {kind: "range.fill", sheetId, range, options: {kind: "series", direction: "down", seriesType: "date", step: 1}});
      expect(outcome.status).toBe("committed");
      expect(outcome.validation ?? []).toEqual([]);
      const cells = r.snapshot().cells(sheetId, range); expect(cells).toHaveLength(4);
      expect(cells.map(c => c.cell.value)).toEqual(values.map(value => ({kind: "number", value})));
      expect(cells.map(c => c.cell.source)).toEqual(Array(4).fill({kind: "number", fractionDigits: mode === "decimal" ? 2 : 0, isPercent: false}));
      expect(r.snapshot().sheet(sheetId).dataValidationRules).toHaveLength(2);
    } finally {r.dispose();}
  }
});

it("typed temporal seeds retain temporal provenance when filled under General", async () => {
  for (const operation of ["autofill", "series"] as const) {
    const r = createWorkbookRuntime({}, error => {throw error;});
    try {
      await r.execute({kind: "cells.write", sheetId, writes: ["2024-01-02", "2024-01-03"].map((input, row) => ({row, col: 0, input}))});
      await r.execute({kind: "cells.format", sheetId, writes: [0, 1].map(row => ({row, col: 0, format: {displayFormat: "General"}}))});
      expect((await r.execute(operation === "autofill" ? {kind: "range.autofill", sheetId, source: {start: coord, end: {row: 1, col: 0}}, target: {row: 3, col: 0}}
        : {kind: "range.fill", sheetId, range, options: {kind: "series", direction: "down", seriesType: "number", step: 1}})).status).toBe("committed");
      const cells = r.snapshot().cells(sheetId, range); expect(cells).toHaveLength(4);
      expect(cells.map(c => c.cell.source)).toEqual(Array(4).fill({kind: "temporal", temporalKind: "date"}));
      expect(cells.map(c => c.cell.value)).toEqual([{kind: "number", value: 45293}, {kind: "number", value: 45294}, {kind: "number", value: 45295}, {kind: "number", value: 45296}]);
    } finally {r.dispose();}
  }
});


it.each(["General", "0.00"])("date-grouped pivot refresh surfaces numeric source reformatting as %s", async displayFormat => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    await r.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "Date"}, {row: 1, col: 0, input: "2024-01-02"}]});
    // Remove the typed cell format so the column reformat is the effective one.
    await r.execute({kind: "cells.clearFormatting", sheetId, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]});
    await r.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: coord, end: {row: 1048575, col: 0}}], format: {displayFormat: "m/d/yy"}});
    for (const [index, grouped] of [true, false].entries()) {
      expect((await r.execute({kind: "pivot.create", name: grouped ? "Grouped" : "Plain", sheetId, anchor: {row: 5, col: 3 + index * 3},
        source: {kind: "range", sheetId, range: {start: coord, end: {row: 1, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"},
        definition: {rowFieldIds: ["date"], columnFieldIds: [], filters: [],
          measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count"}],
          ...(grouped ? {dateGroupings: [{fieldId: "date", levels: ["day"]}]} : {})},
      })).status).toBe("committed");
    }
    if (displayFormat === "General") await r.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {displayFormat}}]});
    else await r.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: coord, end: {row: 1048575, col: 0}}], format: {displayFormat}});
    expect(r.snapshot().format(sheetId, {row: 1, col: 0}).format?.displayFormat).toBe(displayFormat);
    const before = r.snapshot(), retained = before.pivotEditor("pivot-1");
    expect(await r.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]})).toMatchObject({status: "rejected", code: "invalidDefinition", message: 'Pivot field "date" is not a date or date-time field.'});
    expect(r.snapshot()).toBe(before);
    expect(r.snapshot().pivotEditor("pivot-1")).toEqual(retained);
    expect((await r.execute({kind: "pivot.refresh", pivotIds: ["pivot-2"]})).status).toBe("committed");
    expect(r.snapshot().pivotReports()).toHaveLength(2);
    expect(r.snapshot().pivotEditor("pivot-2")?.retained?.fields).toEqual([{id: "date", name: "Date", sourceColumn: 0, kind: "number", displayFormat}]);
    expect(r.snapshot().pivotEditor("pivot-1")?.retained?.resultRevision).toBe(1);
    expect(r.snapshot().pivotEditor("pivot-2")?.retained?.resultRevision).toBe(2);
  } finally {r.dispose();}
});
