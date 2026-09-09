import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("sets scalar cell values", async () => {
  await checkInputs({}, [["42", 42], ["hello", "hello"], ["TRUE", true]]);
});

it("accepts localized French booleans as scalar cell values", async () => {
  await checkInputs({}, [["VRAI", true], ["FAUX", false]]);
});

it("parses spreadsheet numeric literals while rejecting JS-only ones", async () => {
  await checkInputs({}, [["1e3", 1000], ["0x10", "0x10"], ["Infinity", "Infinity"]]);
});

it("parses temporal literals into spreadsheet serial numbers", async () => {
  await checkInputs({}, [["1/2/2024", 45293], ["15:04:05", 0.6278356481481482, true], ["2024-01-02 15:04:05", 45293.62783564815, true]]);
});

it("keeps ambiguous non-temporal slash input as text", async () => {
  await checkInputs({}, [["1/2", "1/2"]]);
});

it("parses locale-ordered slash dates using the engine locale", async () => {
  await checkInputs({locale: "en-GB"}, [["2/1/2024", 45293]]);
});

it("parses slash dates using the explicit date-order preference", async () => {
  await checkInputs({locale: "en-US", dateOrderPreference: "dmy"}, [["2/1/2024", 45293]]);
});

it("parses localized numeric literals using configured separators", async () => {
  await checkInputs({locale: "en-US", decimalSeparator: ",", thousandsSeparator: "."}, [["1.234,5", 1234.5]]);
});

async function checkInputs(settings: NonNullable<Parameters<typeof createWorkbookRuntime>[0]>["settings"],
  fixtures: readonly (readonly [string, string | number | boolean, boolean?])[]) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings}, () => {}), sheetId = "sheet-1";
  const checkValues = (current: ReturnType<typeof createWorkbookRuntime>) => {
    fixtures.forEach(([, expected, approximate], col) => {
      const value = current.snapshot().cell(sheetId, {row: 0, col})?.value;
      if (typeof expected === "number") {
        expect(value).toMatchObject({kind: "number"});
        if (typeof value !== "object" || value === null || value.kind !== "number") throw new Error("Expected numeric literal");
        if (approximate) expect(value.value).toBeCloseTo(expected, 10);
        else expect(value.value).toBe(expected);
      } else expect(value).toBe(expected);
    });
  };
  try {
    for (const [col, [input]] of fixtures.entries()) {
      const before = runtime.snapshot().document();
      const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col, input}]});
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected scalar write");
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo");
      expect(runtime.snapshot().document()).toEqual(before);
      await runtime.restore(result.commit.history, "redo");
      expect(runtime.snapshot().document()).toEqual(after);
    }
    checkValues(runtime);
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected scalar reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(document); checkValues(loaded.runtime);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
}
