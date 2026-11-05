import {afterEach, expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {synchronousPivotComputationExecutor, type PivotComputationExecutor} from "@msheet/pivot";
import {createWorkbookRuntime, loadWorkbookRuntime, type DataValidationDefinition, type WorkbookCommand} from "../index";

const sheetId = "sheet-1", origin = {row: 0, col: 0};
afterEach(() => {vi.useRealTimers(); vi.unstubAllEnvs();});

it("replays the captured local calendar across zones and refreshes volatile dates on the next edit with exact undo", async () => {
  vi.stubEnv("TZ", "America/Los_Angeles");
  const instant = Date.parse("2027-01-01T00:30:00Z");
  const savedOffset = new Date(instant).getTimezoneOffset();
  expect(savedOffset).toBe(480);
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(instant);
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    settings: {locale: "fr-FR", dateOrderPreference: "dmy"}}, error => {throw error;});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
      {...origin, input: '=DATEVALUE("1/2")'}, {row: 1, col: 0, input: '=DATEVALUE("1-Feb")'},
      {row: 2, col: 0, input: "=TODAY()"}, {row: 3, col: 0, input: "=A3+1"},
      {row: 4, col: 0, input: "46387"}, {row: 5, col: 0, input: "=NOW()"},
    ]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 4, col: 0}, end: {row: 4, col: 0}}],
      condition: {type: "date", operator: "today"}, format: {bold: true},
    }})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: origin, end: origin}], condition: {type: "formula", formula: '=DATEVALUE("1-Feb")=46054'},
      format: {italic: true},
    }})).toMatchObject({status: "committed"});
    const saved = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    vi.stubEnv("TZ", "Europe/Paris");
    expect(new Date(instant).getTimezoneOffset()).toBe(-60);
    expect(new Date(instant).getTimezoneOffset()).not.toBe(savedOffset);
    const loaded = loadWorkbookRuntime(saved, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, resultAgreement: "strict"}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      const before = loaded.runtime.snapshot();
      expect([0, 1, 2, 3, 4].map(row => before.cell(sheetId, {row, col: 0})?.value)).toEqual([
        {kind: "number", value: 46054}, {kind: "number", value: 46054},
        {kind: "number", value: 46387}, {kind: "number", value: 46388}, {kind: "number", value: 46387},
      ]);
      expect(before.cell(sheetId, {row: 5, col: 0})?.value).toMatchObject({kind: "number", value: expect.closeTo(46387.6875, 10)});
      expect(before.document().sheets[sheetId].conditionalFormats).toHaveLength(2);
      expect(before.format(sheetId, {row: 4, col: 0}).format?.bold).toBe(true);
      expect(before.format(sheetId, origin).format?.italic).toBe(true);
      const edit = await loaded.runtime.execute({kind: "cells.edit", sheetId, row: 0, col: 1, input: "1"});
      expect(edit.status).toBe("committed");
      if (edit.status !== "committed") throw new Error("Expected edit");
      const after = loaded.runtime.snapshot();
      expect([0, 1, 2, 3].map(row => after.cell(sheetId, {row, col: 0})?.value)).toEqual([
        {kind: "number", value: 46054}, {kind: "number", value: 46054},
        {kind: "number", value: 46388}, {kind: "number", value: 46389},
      ]);
      expect(after.cell(sheetId, {row: 5, col: 0})?.value).toMatchObject({kind: "number", value: expect.closeTo(46388.0625, 10)});
      expect(after.format(sheetId, {row: 4, col: 0}).format?.bold).not.toBe(true);
      expect(after.format(sheetId, origin).format?.italic).not.toBe(true);
      expect(await loaded.runtime.restore(edit.commit.history, "undo")).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().document()).toEqual(before.document());
      expect(loaded.runtime.snapshot().format(sheetId, {row: 4, col: 0}).format?.bold).toBe(true);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("retains distinct per-cell clocks differing only by offset through decode", async () => {
  vi.stubEnv("TZ", "America/Los_Angeles");
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2027-01-01T00:30:00Z"));
  const random = vi.spyOn(Math, "random").mockReturnValue(0.25);
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, settings: {locale: "fr-FR"}}, error => {throw error;});
  try {
    expect(await runtime.execute({kind: "cells.edit", sheetId, ...origin, input: '=DATEVALUE("1-Feb")'})).toMatchObject({status: "committed"});
    vi.stubEnv("TZ", "Europe/Paris");
    expect(await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 0, input: '=DATEVALUE("1-Feb")'})).toMatchObject({status: "committed"});
    const document = runtime.snapshot().document();
    expect(document.results.formulaEvaluations[sheetId]).toEqual([
      {row: 0, col: 0, data: {time: 1798763400000, timeZoneOffsetMinutes: -480, randomSeed: 1073741824}},
      {row: 1, col: 0, data: {time: 1798763400000, timeZoneOffsetMinutes: 60, randomSeed: 1073741824}},
    ]);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, resultAgreement: "strict"}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      expect([0, 1].map(row => loaded.runtime.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual([
        {kind: "number", value: 46054}, {kind: "number", value: 46419},
      ]);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose(); random.mockRestore();}
});

it.each([undefined, 1.5, 1081, -1081])("rejects an invalid captured offset %s in workbook and per-cell replay inputs", async offset => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    expect(await runtime.execute({kind: "cells.edit", sheetId, ...origin, input: "=1"})).toMatchObject({status: "committed"});
    for (const target of ["workbook", "cell"]) {
      const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
      const input = target === "workbook" ? document.results.evaluation : document.results.formulaEvaluations[sheetId][0].data;
      if (offset === undefined) delete input.timeZoneOffsetMinutes;
      else input.timeZoneOffsetMinutes = offset;
      expect(document.results.formulaEvaluations[sheetId]).toHaveLength(1);
      const loaded = loadWorkbookRuntime(document, {}, error => {throw error;});
      if (loaded.status === "loaded") loaded.runtime.dispose();
      expect(loaded).toEqual({status: "rejected", code: "invalidDocument", message: "Invalid document evaluation inputs."});
    }
  } finally {runtime.dispose();}
});

it("DV numeric text bounds use the command's captured offset near New Year", async () => {
  vi.stubEnv("TZ", "America/Los_Angeles");
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2027-01-01T00:30:00Z"));
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, settings: {locale: "fr-FR"}}, error => {throw error;});
  try {
    expect(await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: origin, end: origin}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "lessThanOrEqual", operand: {kind: "formula", formula: '="1-Feb"'}},
    }})).toMatchObject({status: "committed"});
    expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toHaveLength(1);
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "cells.edit", sheetId, ...origin, input: "46400"})).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before);
    expect(before.document().results.evaluation.timeZoneOffsetMinutes).toBe(-480);
    vi.stubEnv("TZ", "Europe/Paris");
    expect(await runtime.execute({kind: "cells.edit", sheetId, ...origin, input: "46400"})).toMatchObject({status: "committed"});
    expect(runtime.snapshot().cell(sheetId, origin)?.value).toEqual({kind: "number", value: 46400});
    expect(runtime.snapshot().document().results.evaluation.timeZoneOffsetMinutes).toBe(60);
  } finally {runtime.dispose();}
});

it.each([
  ["numeric DATEVALUE", {kind: "number", mode: "decimal", operator: "lessThanOrEqual",
    operand: {kind: "formula", formula: '=DATEVALUE("1-Feb")'}}, "46400", "46420", 46400],
  ["custom DATEVALUE", {kind: "customFormula", formula: '=A1<=DATEVALUE("1-Feb")', formulaAnchor: origin}, "46400", "46420", 46400],
  ["custom TODAY", {kind: "customFormula", formula: "=A1<=TODAY()", formulaAnchor: origin}, "46388", "46389", 46388],
] satisfies [string, DataValidationDefinition["condition"], string, string, number][])(
  "DV %s evaluates calendars with the captured offset before and after reload", async (_name, condition, input, aboveBound, expectedValue) => {
    vi.stubEnv("TZ", "America/Los_Angeles");
    const instant = Date.parse("2027-01-01T00:30:00Z");
    const savedOffset = new Date(instant).getTimezoneOffset();
    expect(savedOffset).toBe(480);
    vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(instant);
    const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, settings: {locale: "fr-FR"}};
    const runtime = createWorkbookRuntime(options, error => {throw error;});
    try {
      expect(await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
        ranges: [{start: origin, end: origin}], allowBlank: false, invalidBehavior: "reject", condition,
      }})).toMatchObject({status: "committed"});
      const before = runtime.snapshot();
      expect(before.document().sheets[sheetId].dataValidationRules).toHaveLength(1);
      expect(before.document().results.evaluation.timeZoneOffsetMinutes).toBe(-480);
      expect(await runtime.execute({kind: "cells.edit", sheetId, ...origin, input})).toMatchObject({status: "rejected", code: "dataValidation"});
      expect(runtime.snapshot()).toBe(before);
      vi.stubEnv("TZ", "Europe/Paris");
      expect(new Date(instant).getTimezoneOffset()).toBe(-60);
      expect(new Date(instant).getTimezoneOffset()).not.toBe(savedOffset);
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(before.document())), {...options, resultAgreement: "strict"}, error => {throw error;});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw new Error(loaded.message);
      try {
        expect(loaded.runtime.snapshot().document()).toEqual(before.document());
        expect(await loaded.runtime.execute({kind: "cells.edit", sheetId, ...origin, input})).toMatchObject({status: "committed"});
        expect(loaded.runtime.snapshot().cell(sheetId, origin)?.value).toEqual({kind: "number", value: expectedValue});
        const accepted = loaded.runtime.snapshot();
        expect(accepted.document().results.evaluation.timeZoneOffsetMinutes).toBe(60);
        expect(accepted.document().sheets[sheetId].dataValidationRules).toHaveLength(1);
        expect(await loaded.runtime.execute({kind: "cells.edit", sheetId, ...origin, input: aboveBound})).toMatchObject({status: "rejected", code: "dataValidation"});
        expect(loaded.runtime.snapshot()).toBe(accepted);
      } finally {loaded.runtime.dispose();}
    } finally {runtime.dispose();}
  });

it.each(["authored definition", "pivot refresh"] as const)(
  "%s retains its captured offset through suspended re-preparation, reload and exact history restoration", async kind => {
    vi.stubEnv("TZ", "America/Los_Angeles");
    const instant = Date.parse("2027-01-01T00:30:00Z");
    const savedOffset = new Date(instant).getTimezoneOffset();
    expect(savedOffset).toBe(480);
    vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(instant);
    let hold = false;
    const releases: (() => void)[] = [];
    let pause!: () => void;
    const paused = new Promise<void>(resolve => {pause = resolve;});
    const pivotComputationExecutor: PivotComputationExecutor = {execute(input, limits) {
      const execution = synchronousPivotComputationExecutor.execute(input, limits);
      if (!hold) return execution;
      let resume!: () => void;
      const ready = new Promise<void>(resolve => {resume = resolve;});
      releases.push(resume);
      pause();
      return {result: Promise.all([ready, execution.result]).then(([, output]) => output),
        get allocatedCells() {return execution.allocatedCells;}, cancel() {execution.cancel(); resume();}};
    }};
    const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, settings: {locale: "fr-FR"}};
    const runtime = createWorkbookRuntime({...options, pivotComputationExecutor}, error => {throw error;});
    const definition = {rowFieldIds: [], columnFieldIds: [], filters: [],
      measures: [{id: "total", sourceFieldId: "sales", caption: "Total Sales", summarizeBy: "sum" as const}]};
    try {
      expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
        {...origin, input: "Sales"}, {row: 1, col: 0, input: "10"}, {row: 2, col: 0, input: "20"},
      ]})).toMatchObject({status: "committed"});
      expect(await runtime.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
        source: {kind: "range", sheetId, range: {start: origin, end: {row: 2, col: 0}}, fieldIds: ["sales"], refreshPolicy: "manual"}, definition,
      })).toMatchObject({status: "committed"});
      expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
        {row: 0, col: 2, input: '=TODAY()+GETPIVOTDATA("Total Sales",$E$1)*0'},
        {row: 1, col: 2, input: '=DATEVALUE("1-Feb")+GETPIVOTDATA("Total Sales",$E$1)*0'},
        {row: 1, col: 0, input: "20"},
      ]})).toMatchObject({status: "committed"});
      const initial = runtime.snapshot();
      expect(initial.pivotReports()).toHaveLength(1);
      expect(initial.cell(sheetId, {row: 1, col: 5})?.value).toEqual({kind: "number", value: 30});
      expect([0, 1].map(row => initial.cell(sheetId, {row, col: 2})?.value)).toEqual([
        {kind: "number", value: 46387}, {kind: "number", value: 46054},
      ]);
      const command: WorkbookCommand = kind === "pivot refresh" ? {kind: "pivot.refresh", pivotIds: ["pivot-1"]}
        : {kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition,
          measures: [{...definition.measures[0], summarizeBy: "average"}]}}]};
      hold = true;
      const ticket = runtime.submit(command);
      await paused;
      expect(releases).toHaveLength(1);
      expect(runtime.snapshot()).toBe(initial);
      expect(runtime.pendingCommandCount()).toBe(1);
      vi.stubEnv("TZ", "Europe/Paris");
      expect(new Date(instant).getTimezoneOffset()).toBe(-60);
      expect(new Date(instant).getTimezoneOffset()).not.toBe(savedOffset);
      // Calculation-only publication is compatible with both preparers, but
      // forces their suspended candidates to be prepared against a newer base.
      expect(await runtime.execute({kind: "workbook.recalculate", mode: "all"})).toMatchObject({status: "committed"});
      const before = runtime.snapshot();
      expect(before.document().results.evaluation.timeZoneOffsetMinutes).toBe(60);
      expect([0, 1].map(row => before.cell(sheetId, {row, col: 2})?.value)).toEqual([
        {kind: "number", value: 46388}, {kind: "number", value: 46419},
      ]);
      hold = false; releases[0]();
      const outcome = await ticket.result;
      expect(outcome.status).toBe("committed");
      if (outcome.status !== "committed") throw new Error(outcome.status);
      expect(outcome.commit.before).toBe(before);
      expect(outcome.commit.origin).toEqual({kind: "command", identity: ticket.identity});
      expect(runtime.pendingCommandCount()).toBe(0);
      const after = runtime.snapshot();
      expect(after.pivotReports()).toHaveLength(1);
      expect(after.document().results.evaluation).toMatchObject({time: 1798763400000, timeZoneOffsetMinutes: -480});
      expect(after.document().results.formulaEvaluations[sheetId]).toHaveLength(2);
      expect(after.document().results.formulaEvaluations[sheetId].map(entry => [entry.row, entry.col, entry.data.timeZoneOffsetMinutes])).toEqual([
        [0, 2, -480], [1, 2, -480],
      ]);
      expect([0, 1].map(row => after.cell(sheetId, {row, col: 2})?.value)).toEqual([
        {kind: "number", value: 46387}, {kind: "number", value: 46054},
      ]);
      // Definition edits retain the manual source capture (10, 20); refresh
      // explicitly captures the edited source (20, 20).
      expect(after.cell(sheetId, {row: 1, col: 5})?.value).toEqual({kind: "number", value: kind === "pivot refresh" ? 40 : 15});
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {...options, resultAgreement: "strict"}, error => {throw error;});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw new Error(loaded.message);
      try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
      expect(await runtime.restore(outcome.commit.history, "undo")).toMatchObject({status: "committed"});
      expect(runtime.snapshot().document()).toEqual(before.document());
      expect(await runtime.restore(outcome.commit.history, "redo")).toMatchObject({status: "committed"});
      expect(runtime.snapshot().document()).toEqual(after.document());
    } finally {runtime.dispose();}
  });
