import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime} from "../index";

const sheetId = "sheet-1";
const options = {rows: 30, cols: 12, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};

it("distinguishes blank from a formula empty string and recalculates logical conditions with forced fallback agreement", async () => {
  vi.useFakeTimers({toFake: ["Date"]});
  vi.setSystemTime(new Date("2024-01-01T00:00:00Z"));
  vi.spyOn(Math, "random").mockReturnValue(0.5);
  const fallbackPacks = FORMULA_FUNCTION_PACKS.map(pack => ({...pack,
    functions: pack.functions?.map(definition => ({...definition, compiledCall: undefined})),
  }));
  const runtimes = [createWorkbookRuntime(options, () => {}),
    createWorkbookRuntime({...options, formulaFunctionPacks: fallbackPacks}, () => {})];
  try {
    for (const runtime of runtimes) {
      expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
        {row: 0, col: 0, input: '=""'},
        {row: 0, col: 1, input: '=IF(A1,1,0)'},
        {row: 0, col: 2, input: '=IF(A2,1,0)'},
        {row: 0, col: 3, input: '=NOT(A1)'},
        {row: 0, col: 4, input: '=NOT(A2)'},
      ]})).status).toBe("committed");
      expect([0,1,2,3,4].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value))
        .toEqual(["", {kind: "error", type: "#VALUE!"}, {kind: "number", value: 0}, {kind: "error", type: "#VALUE!"}, true]);
      const captured = runtime.snapshot();
      expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: '=TRUE'}]})).status).toBe("committed");
      expect([0,1,2,3,4].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value))
        .toEqual([true, {kind: "number", value: 1}, {kind: "number", value: 0}, false, true]);
      expect(captured.cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "error", type: "#VALUE!"});
    }
    expect(runtimes[0].snapshot().document()).toEqual(runtimes[1].snapshot().document());
  } finally {
    for (const runtime of runtimes) runtime.dispose();
    vi.restoreAllMocks();
    vi.useRealTimers();
  }
});

it("uses evaluated reference identity for logical aggregates through names and reference-returning functions", async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: '2,5'}, {row: 3, col: 0, input: 'a'},
      {row: 7, col: 0, input: '="TRUE"'}, {row: 9, col: 0, input: '="FALSE"'},
    ]})).status).toBe("committed");
    for (const [name, row] of [["nm",7],["nm_text",3],["nm_false",9]] as const) {
      expect((await runtime.execute({kind: "name.setRange", name, sheetId, start: {row, col: 0}})).status).toBe("committed");
    }
    const formulas = [
      '=AND(INDIRECT("A8"))', '=AND(INDEX(A1:A10,8))', '=AND(nm)',
      '=OR(A21)', // loc11 blank-reference evidence (the probe's NM3 was a cell).
      '=LET(x,A8,AND(x))',
      '=AND(A20,TRUE)', // loc11 blank-reference evidence (the probe's NM2 was a cell).
      '=NOT(nm)', '=IF(nm,1,0)',
      '=AND(OFFSET(A8,0,0))', '=AND(CHOOSE(1,A8))',
      '=AND(A8&"")', '=AND(IF(1,"TRUE"))',
      '=AND(nm_text,TRUE)', // rule-derived, unprobed
      '=OR(nm_false)', // rule-derived, unprobed
    ];
    expect(formulas).toHaveLength(14);
    expect((await runtime.execute({kind: "cells.write", sheetId,
      writes: formulas.map((input, row) => ({row, col: 2, input}))})).status).toBe("committed");
    const andEmpty = {kind: "error", type: "#VALUE!", message: "AND found no logical values"};
    const orEmpty = {kind: "error", type: "#VALUE!", message: "OR found no logical values"};
    expect(formulas.map((_input, row) => runtime.snapshot().cell(sheetId, {row, col: 2})?.value)).toEqual([
      andEmpty, andEmpty, andEmpty, orEmpty, andEmpty, true, false, {kind: "number", value: 1},
      andEmpty, andEmpty, true, true, true, orEmpty,
    ]);
    // A separate, unobstructed UNIQUE anchor proves invalid flags precede spilling.
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 5, input: '=UNIQUE(A1:A3,"a")'},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 5})?.value).toEqual({kind: "error", type: "#VALUE!"});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 5})).toBeUndefined();
  } finally {runtime.dispose();}
});

it("selects IF array hyperlinks with logical text and clears destinations on invalid conditions", async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0,
      input: '=IF({"a","TRUE","FALSE",""},HYPERLINK("https://example.test/yes","Y"),HYPERLINK("https://example.test/no","N"))'}]})).status).toBe("committed");
    expect([0,1,2,3].map(col => {
      const cell = runtime.snapshot().cell(sheetId, {row: 0, col});
      return [cell?.value, cell?.formulaHyperlinkTarget ?? null];
    })).toEqual([
      [{kind: "error", type: "#VALUE!"}, null], ["Y", "https://example.test/yes"],
      ["N", "https://example.test/no"], [{kind: "error", type: "#VALUE!"}, null],
    ]);
  } finally {runtime.dispose();}
});

it("keeps custom-rule final text conversion and accepts the error outcome from an IF over empty text", async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    const point = {row: 0, col: 0};
    const definition = {ranges: [{start: point, end: point}], allowBlank: false, invalidBehavior: "reject" as const,
      condition: {kind: "customFormula" as const, formula: '="FALSE"', formulaAnchor: point}};
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...point, input: '=""'}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, point)?.value).toBe("");
    expect((await runtime.execute({kind: "dataValidation.update", sheetId, ruleId: "rule-1", definition: {
      ...definition, condition: {...definition.condition, formula: '=IF(A1,TRUE,FALSE)'},
    }})).status).toBe("committed");
    const outcome = await runtime.execute({kind: "cells.write", sheetId, writes: [{...point, input: '=IF(FALSE,1,"")'}]});
    expect(outcome.status).toBe("committed");
    expect(outcome.validation).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, point)?.value).toBe("");
  } finally {runtime.dispose();}
});
