import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookRuntimeOptions} from "../index";

it("clears a cell when the input becomes empty", async () => {
  await scenario("en-US", async (runtime, write) => {
    await write(0, "42"); await write(0, "");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  });
});

it("evaluates formulas and recalculates dependencies", async () => {
  await scenario("en-US", async (runtime, write) => {
    await write(0, "10"); await write(1, "20"); await write(2, "=A1+B1");
    expectNumber(runtime, 2, 30);
    await write(0, "5"); expectNumber(runtime, 2, 25);
  });
});

it("evaluates percent literals inside formulas", async () => {
  await scenario("en-US", async (runtime, write) => {
    await write(0, "200"); await write(1, "=A1 * 20%"); expectNumber(runtime, 1, 40);
  });
});

it("evaluates exponentiation inside formulas", async () => {
  await scenario("en-US", async (runtime, write) => {
    await write(0, "12"); await write(1, "=A1^2"); expectNumber(runtime, 1, 144);
  });
});

it("applies postfix percent to formula expressions", async () => {
  await scenario("en-US", async (runtime, write) => {
    await write(0, "10"); await write(1, "=A1+5"); await write(2, "=(A1+5)%"); expectNumber(runtime, 2, 0.15);
  });
});

it("treats a leading plus as formula shorthand and canonicalizes storage", async () => {
  await scenario("en-US", async (runtime, write) => {
    await write(0, "10"); await write(1, "20"); await write(2, "+A1+B1");
    expectNumber(runtime, 2, 30, "=A1+B1");
  });
});

it("canonicalizes English function aliases on storage", async () => {
  await scenario("en-US", async (runtime, write) => {
    await write(0, "10"); await write(1, "20"); await write(2, "=AVG(A1:B1)");
    expectNumber(runtime, 2, 15, "=AVERAGE(A1:B1)");
  });
});

it("canonicalizes localized French formulas on storage", async () => {
  await scenario("fr-FR", async (runtime, write) => {
    await write(0, "10"); await write(1, "20"); await write(2, "=SOMME(A1;B1)");
    expectNumber(runtime, 2, 30, "=SUM(A1,B1)");
  });
});

it("canonicalizes decimal comma formulas outside function calls", async () => {
  await scenario("fr-FR", async (runtime, write) => {
    await write(0, "=1,5+2"); expectNumber(runtime, 0, 3.5, "=1.5+2");
  });
});

it("canonicalizes decimal commas inside semicolon-separated function calls", async () => {
  await scenario("fr-FR", async (runtime, write) => {
    await write(0, "=SOMME(1,5;2)"); expectNumber(runtime, 0, 3.5, "=SUM(1.5,2)");
  });
});

it("evaluates localized array formulas and canonicalizes French aliases", async () => {
  await scenario("fr-FR", async (runtime, write) => {
    await write(0, "1"); await write(1, "4"); await write(0, "2", 1); await write(1, "3", 1);
    await write(3, "=SOMME(DANSCOL(A1:B2))");
    await write(3, "=SOMME(ASSEMB.H(A1:A2;B1:B2))", 1);
    await write(3, "=SOMME(PRENDRE(TRIER(A1:B2;2;-1);1;2))", 2);
    expectNumber(runtime, 3, 10, "=SUM(TOCOL(A1:B2))");
    expectNumber(runtime, 3, 10, "=SUM(HSTACK(A1:A2,B1:B2))", 1);
    expectNumber(runtime, 3, 5, "=SUM(TAKE(SORT(A1:B2,2,-1),1,2))", 2);
  });
});

it("evaluates locale-aware conversion functions and canonicalizes French aliases", async () => {
  await scenario("fr-FR", async (runtime, write) => {
    await write(0, '=CNUM("1.234,5")');
    await write(1, '=DATEVAL("02/01/2024 15:04:05")');
    await write(2, '=TEMPSVAL("02/01/2024 15:04:05")');
    expectNumber(runtime, 0, 1234.5, '=VALUE("1.234,5")');
    expectNumber(runtime, 1, 45293, '=DATEVALUE("02/01/2024 15:04:05")');
    const cell = runtime.snapshot().cell("sheet-1", {row: 0, col: 2});
    expect(cell?.input).toBe('=TIMEVALUE("02/01/2024 15:04:05")');
    const value = cell?.value;
    expect(value).toMatchObject({kind: "number"});
    if (!value || typeof value !== "object" || value.kind !== "number") throw new Error("Expected time serial");
    expect(value.value).toBeCloseTo(0.6278356481481482, 10);
  }, {decimalSeparator: ",", thousandsSeparator: "."});
});

function expectNumber(runtime: WorkbookRuntime, col: number, value: number, input?: string, row = 0) {
  const cell = runtime.snapshot().cell("sheet-1", {row, col});
  expect(cell?.value).toEqual({kind: "number", value});
  if (input !== undefined) expect(cell?.input).toBe(input);
}

async function scenario(locale: string, run: (runtime: WorkbookRuntime, write: (col: number, input: string, row?: number) => Promise<void>) => Promise<void>, settings?: WorkbookRuntimeOptions["settings"]) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {locale, ...settings}, formulaFunctionPacks: fullPreset}, () => {});
  try {
    await run(runtime, async (col, input, row = 0) => {
      const before = runtime.snapshot().document();
      const result = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row, col, input}]});
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected formula fixture write");
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw new Error("Expected canonical formula reload");
      try {expect(loaded.runtime.snapshot().document()).toEqual(after);}
      finally {loaded.runtime.dispose();}
    });
  } finally {runtime.dispose();}
}
