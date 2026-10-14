import {expect, it} from "vitest";
import {parse} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
import {collectFormulaDependencies} from "../features/formula-order";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";

it("permits owned arithmetic ASTs only when every descendant stays inside the evaluator", () => {
  for (const formula of ['1', '"text"', 'TRUE', '#REF!', 'A1', 'Sheet1!A1', '-A1+20%', 'A1&B1', 'A1<>B1'])
    expect(collectFormulaDependencies(parse(tokenize(formula))).canEvaluateOwnedAst, formula).toBe(true);
  for (const formula of ['SUM(A1)', '1+SUM(A1)', 'NamedValue', 'A1:A2', '{1,2}', 'Sales[Amount]'])
    expect(collectFormulaDependencies(parse(tokenize(formula))).canEvaluateOwnedAst, formula).toBe(false);
});

it("keeps mutable extension arguments detached on every recalculation and native replay", async () => {
  const seen: string[] = [];
  const packs: FormulaFunctionPack[] = [{functions: [{id: "rewrite", canonicalName: "REWRITE", category: "test",
    impl(args, ctx, evaluate) {
      const arg = args[0];
      if (arg.type !== "binaryOp" || arg.right.type !== "number") throw Error("Expected arithmetic argument");
      seen.push(arg.right.literal);
      arg.right.literal = String(Number(arg.right.literal) + 1);
      return evaluate(arg, ctx);
    },
  }]}];
  const runtime = createWorkbookRuntime({formulaFunctionPacks: packs}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "1"}, {row: 0, col: 1, input: "=REWRITE(A1+2)+1"}, {row: 0, col: 2, input: "=A1+2"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 5});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 2})?.value).toEqual({kind: "number", value: 3});
    const edited = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "2"}]});
    if (edited.status !== "committed") throw Error("Expected source edit");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 6});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 2})?.value).toEqual({kind: "number", value: 4});
    const document = runtime.snapshot().document();
    expect((await runtime.restore(edited.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 5});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 2})?.value).toEqual({kind: "number", value: 3});
    expect((await runtime.restore(edited.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(document);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {formulaFunctionPacks: packs}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {
      try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
    }
    expect(seen.length).toBeGreaterThanOrEqual(3);
    expect(seen.every(literal => literal === "2")).toBe(true);
  } finally {runtime.dispose();}
});
