import {expect, it} from "vitest";
import {parse} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
import {collectFormulaDependencies} from "../features/formula-order";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";
import {FORMULA_FUNCTION_PACK as logical} from "@msheet/formula-pack-logical";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

it("permits owned arithmetic ASTs only when every descendant stays inside the evaluator", () => {
  for (const formula of ['1', '"text"', 'TRUE', '#REF!', 'A1', 'Sheet1!A1', '-A1+20%', 'A1&B1', 'A1<>B1'])
    expect(collectFormulaDependencies(parse(tokenize(formula))).canEvaluateOwnedAst, formula).toBe(true);
  for (const formula of ['SUM(A1)', '1+SUM(A1)', 'IF(A1,B1,C1)', 'NamedValue', 'A1:A2', '{1,2}', 'Sales[Amount]'])
    expect(collectFormulaDependencies(parse(tokenize(formula))).canEvaluateOwnedAst, formula).toBe(false);
});

it("uses a custom IF's captured implementation and detaches its arguments on every fallback", async () => {
  const sourceIf = logical.functions?.find(definition => definition.id === "if");
  if (!sourceIf) throw Error("Missing built-in IF");
  const seen: string[] = [];
  const packs: FormulaFunctionPack[] = [{functions: [{...sourceIf,
    impl(args, ctx, evaluate) {
      const condition = args[0];
      if (condition?.type !== "binaryOp" || condition.right.type !== "number") throw Error("Expected expression");
      seen.push(condition.right.literal);
      condition.right.literal = "999";
      evaluate(condition, ctx);
      return ctx.numeric.fromNumber(42);
    },
  }]}];
  const runtime = createWorkbookRuntime({formulaFunctionPacks: packs}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "1"}, {row: 0, col: 1, input: "5"}, {row: 0, col: 2, input: "7"},
      {row: 0, col: 3, input: "=IF(A1+2,B1,C1)"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 3})?.value).toEqual({kind: "number", value: 42});
    const edited = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "2"}]});
    expect(edited.status).toBe("committed");
    if (edited.status !== "committed") throw Error("Expected source edit");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 3})?.value).toEqual({kind: "number", value: 42});
    const document = runtime.snapshot().document();
    expect((await runtime.restore(edited.commit.history, "undo")).status).toBe("committed");
    expect((await runtime.restore(edited.commit.history, "redo")).status).toBe("committed");
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {formulaFunctionPacks: packs}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {
      try {
        expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "3"}]})).status).toBe("committed");
        expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 3})?.value).toEqual({kind: "number", value: 42});
      } finally {loaded.runtime.dispose();}
    }
    expect(seen.length).toBeGreaterThanOrEqual(3);
    expect(seen.every(literal => literal === "2")).toBe(true);
  } finally {runtime.dispose();}
});

it("does not inherit eager compiled capabilities when vectorized implementations are overridden", async () => {
  const formulas = ["=ABS(A1+2)", "=ROUND(A1+2,1)", "=SQRT(A1+2)", "=MOD(A1+2,2)", "=LEN(A1+2)", "=ISNUMBER(A1+2)"];
  const ids = ["abs", "round", "sqrt", "mod", "len", "isnumber"];
  const seen: Record<string, string[]> = Object.fromEntries(ids.map(id => [id, []]));
  const definitions = ids.map((id, index) => {
    const source = FORMULA_FUNCTION_PACKS.flatMap(pack => pack.functions ?? []).find(definition => definition.id === id);
    if (!source?.compiledCall) throw Error(`Missing built-in ${id} capability`);
    return {...source, impl: ((args, ctx, evaluate) => {
      const first = args[0];
      if (first?.type !== "binaryOp" || first.right.type !== "number") throw Error("Expected expression");
      seen[id].push(first.right.literal);
      first.right.literal = "999";
      evaluate(first, ctx);
      return ctx.numeric.fromNumber(42 + index);
    }) satisfies typeof source.impl};
  });
  const packs: FormulaFunctionPack[] = [{functions: definitions}];
  const runtime = createWorkbookRuntime({formulaFunctionPacks: packs}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "1"}, ...formulas.map((input, index) => ({row: 0, col: 3 + index, input})),
    ]})).status).toBe("committed");
    for (let value = 2; value <= 3; value++)
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: String(value)}]})).status).toBe("committed");
    for (let index = 0; index < ids.length; index++)
      expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 3 + index})?.value).toEqual({kind: "number", value: 42 + index});
    const document = runtime.snapshot().document();
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {formulaFunctionPacks: packs}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {
      try {
        expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "4"}]})).status).toBe("committed");
        for (let index = 0; index < ids.length; index++)
          expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 3 + index})?.value).toEqual({kind: "number", value: 42 + index});
      } finally {loaded.runtime.dispose();}
    }
    for (const id of ids) {
      expect(seen[id].length).toBeGreaterThanOrEqual(4);
      expect(seen[id].every(literal => literal === "2")).toBe(true);
    }
  } finally {runtime.dispose();}
});

it("keeps custom SUM range arguments detached and ignores a copied compiled capability", async () => {
  const source = FORMULA_FUNCTION_PACKS.flatMap(pack => pack.functions ?? []).find(definition => definition.id === "sum");
  if (!source?.compiledCall) throw Error("Missing built-in SUM capability");
  const seen: number[] = [];
  const packs: FormulaFunctionPack[] = [{functions: [{...source,
    impl(args, ctx) {
      const range = args[0];
      if (range?.type !== "range") throw Error("Expected range argument");
      seen.push(range.start.row);
      range.start.row = 999;
      return ctx.numeric.fromNumber(42);
    },
  }]}];
  const runtime = createWorkbookRuntime({formulaFunctionPacks: packs}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "1"}, {row: 2, col: 0, input: "3"},
      {row: 0, col: 1, input: "=SUM(A1:A3)"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 2, col: 0, input: "4"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 42});
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())),
      {formulaFunctionPacks: packs}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {
      try {expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 42});}
      finally {loaded.runtime.dispose();}
    }
    expect(seen.length).toBeGreaterThanOrEqual(2);
    expect(seen.every(row => row === 0)).toBe(true);
  } finally {runtime.dispose();}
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
