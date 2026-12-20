import {cancelsAtFormulaRoot} from "@msheet/formula/near-zero";
import {expect, it, vi} from "vitest";
import {parse} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
import {collectFormulaDependencies} from "../features/formula-order";
import {StoredProgramCodec, materializeStoredProgram, readStoredProgramReferences} from "../internal/stored-formula-program";
import * as roots from "../internal/stored-program-root";
import {CellEditor, readStoredCell, readUnobservedStoredCell, storedCells} from "../internal/cell-store";
import type {FormulaProgram} from "../model/formula-program";

function compile(expression: string): FormulaProgram {
  const ast = parse(tokenize(expression)); return {kind: "compiled", ast, cancelsAtRoot: cancelsAtFormulaRoot(ast), ...collectFormulaDependencies(ast)};
}
function finish<T>(plan: Generator<void, T>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}

it("captures mixed initial programs directly without creating stored tokens until a sealed read", () => {
  const codec = new StoredProgramCodec(), builder = codec.createInitialBuilder();
  const expressions = ["01.00+Sheet1!$A1+A$2+$A$3", "SUM(A1:A3)+Book!Rate", "Sales[[#Headers],[Amount]]", '{1.00,"text";TRUE,#REF!}'];
  const create = vi.spyOn(roots, "createStoredProgramRoot").mockImplementation(() => {throw Error("Initial capture created a program token.");});
  try {
    for (let row = 0; row < 130; row++) builder.set(row, 0, compile(expressions[row % 4]));
    builder.set(Number.MAX_SAFE_INTEGER, 4_294_967_296, {kind: "invalid", message: "exact diagnostic"});
    const cells = finish(builder.planFinish());
    create.mockRestore(); codec.close();
    expect([...storedCells(cells)]).toHaveLength(131);
    for (const row of [0, 31, 32, 63, 64, 127, 129]) {
      const stored = readStoredCell(cells, row, 0);
      if (!stored.present) throw Error("Missing initial program");
      expect(materializeStoredProgram(stored.value)).toEqual(compile(expressions[row % 4]));
      const references = readStoredProgramReferences(stored.value);
      expect(references.kind).toBe("compiled"); expect(Object.hasOwn(references, "ast")).toBe(false);
    }
    const invalid = readStoredCell(cells, Number.MAX_SAFE_INTEGER, 4_294_967_296);
    if (!invalid.present) throw Error("Missing invalid program");
    expect(materializeStoredProgram(invalid.value)).toEqual({kind: "invalid", message: "exact diagnostic"});
  } finally {create.mockRestore(); builder.discard(); codec.close();}
});

it("owns source programs, overwrites draft slots and preserves published handles through ordinary edits", () => {
  const codec = new StoredProgramCodec(), builder = codec.createInitialBuilder(), source = compile("A1+1");
  builder.set(0, 0, source);
  if (source.kind !== "compiled" || source.ast.type !== "binaryOp" || source.ast.right.type !== "number") throw Error("Missing source arithmetic AST");
  source.ast.right.literal = "999";
  builder.set(63, 0, compile("A64+2")); builder.set(63, 0, compile("A64+3")); builder.set(64, 0, compile("A65+4"));
  builder.set(65, 0, compile("A66+5")); builder.delete(65, 0); builder.delete(66, 0);
  const base = finish(builder.planFinish()), held = readStoredCell(base, 0, 0);
  if (!held.present) throw Error("Missing held initial program");
  expect(materializeStoredProgram(held.value)).toEqual(compile("A1+1"));
  const overwritten = readStoredCell(base, 63, 0);
  if (!overwritten.present) throw Error("Missing overwritten initial program");
  expect(materializeStoredProgram(overwritten.value)).toEqual(compile("A64+3"));
  const edit = new CellEditor(base); edit.set(63, 0, codec.capture(compile("A64+5")));
  const next = finish(edit.planFinishCells()), retained = readStoredCell(next, 0, 0), changed = readStoredCell(next, 63, 0);
  if (!retained.present || !changed.present) throw Error("Missing edited program");
  expect(retained.value).toBe(held.value); expect(materializeStoredProgram(held.value)).toEqual(compile("A1+1"));
  expect(materializeStoredProgram(changed.value)).toEqual(compile("A64+5"));
  expect([...storedCells(base)]).toHaveLength(3); expect([...storedCells(next)]).toHaveLength(3);
  codec.close();
});

it.each(["return", "throw"] as const)("revokes writes and discards unstarted or suspended compilation finalization with %s", method => {
  for (const start of [false, true]) {
    const codec = new StoredProgramCodec(), builder = codec.createInitialBuilder();
    for (let row = 0; row < 300; row++) builder.set(row, 0, compile(`A${row + 1}+1`));
    const plan = builder.planFinish();
    expect(() => builder.set(400, 0, compile("A401+1"))).toThrow("closed"); expect(() => builder.planFinish()).toThrow("closed");
    if (start) expect(plan.next().done).toBe(false);
    if (method === "return") plan.return(null); else expect(() => plan.throw(Error("stop"))).toThrow("stop");
    expect(plan.next().done).toBe(true); builder.discard(); codec.close();
  }
});

it("keeps empty program stores empty and rejects invalid coordinates before capture", () => {
  const codec = new StoredProgramCodec(), builder = codec.createInitialBuilder();
  expect(() => builder.set(-1, 0, compile("1"))).toThrow();
  expect(() => builder.set(0, Number.MAX_SAFE_INTEGER + 1, compile("1"))).toThrow();
  expect(finish(builder.planFinish())).toBeNull(); codec.close();
});

it("keeps private program reads out of published handle caches without rebinding held roots", () => {
  const codec = new StoredProgramCodec(), builder = codec.createInitialBuilder();
  for (let row = 0; row < 130; row++) builder.set(row, 0, compile(`A${row + 1}+1`));
  const cells = finish(builder.planFinish()), blocks = new Set<object>();
  for (let row = 0; row < 130; row++) {
    const stored = readUnobservedStoredCell(cells, row, 0);
    if (!stored.present) throw Error("Missing private program");
    const {block} = roots.storedProgramPacket(stored.value) as {block: {handles: WeakRef<object>[]}};
    blocks.add(block); expect(block.handles).toHaveLength(0);
    expect(materializeStoredProgram(stored.value)).toEqual(compile(`A${row + 1}+1`));
  }
  expect(blocks.size).toBe(3);
  const held = readStoredCell(cells, 31, 0), privateRead = readUnobservedStoredCell(cells, 31, 0), again = readStoredCell(cells, 31, 0);
  if (!held.present || !privateRead.present || !again.present) throw Error("Missing retained program");
  expect(privateRead.value).not.toBe(held.value); expect(again.value).toBe(held.value);
  expect(materializeStoredProgram(privateRead.value)).toEqual(materializeStoredProgram(held.value)); codec.close();
});
