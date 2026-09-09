import type { ASTNode, StructuredReferenceNode } from "@msheet/formula/ast";
import type { CellRef } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import type { FormulaReference, FormulaNameReference } from "../model/formula-program";

export interface FormulaLocation { readonly sheetId: string; readonly row: number; readonly col: number }
export const formulaLocationKey = (location: FormulaLocation) => JSON.stringify([location.sheetId, location.row, location.col]);

export function collectFormulaReferences(ast: Immutable<ASTNode>): readonly FormulaReference[] {
  return collectFormulaDependencies(ast).references;
}

export function collectFormulaDependencies(ast: Immutable<ASTNode>) {
  const structuredReferences: Immutable<StructuredReferenceNode>[] = [];
  const names = new Map<string, FormulaNameReference>();
  const references = new Map<string, FormulaReference>();
  const pending: { node: Immutable<ASTNode>; bound: ReadonlySet<string> }[] = [{ node: ast, bound: new Set() }];
  function add(start: CellRef, end = start) {
    const reference = {
      sheet: start.sheet ?? end.sheet ?? null,
      top: Math.min(start.row, end.row), bottom: Math.max(start.row, end.row),
      left: Math.min(start.col, end.col), right: Math.max(start.col, end.col),
    };
    references.set(JSON.stringify(reference), reference);
  }
  while (pending.length) {
    const { node, bound } = pending.pop()!;
    const push = (child: Immutable<ASTNode>, names = bound) => pending.push({ node: child, bound: names });
    switch (node.type) {
      case "cellRef": add(node.ref); break;
      case "range": add(node.start, node.end); break;
      case "referenceRange": add(node.start); push(node.end); break;
      case "binaryOp": push(node.left); push(node.right); break;
      case "unaryOp": case "postfixOp": push(node.operand); break;
      case "functionCall": {
        if (node.functionId === "lambda" && node.args.length) {
          const local = new Set(bound);
          for (const parameter of node.args.slice(0, -1)) if (parameter.type === "name" && !parameter.qualifier) local.add(parameter.name.toUpperCase());
          push(node.args[node.args.length - 1], local);
        } else for (const arg of node.args) push(arg);
        break;
      }
      case "call": push(node.callee); for (const arg of node.args) push(arg); break;
      case "arrayConstant": for (const row of node.rows) for (const child of row) push(child); break;
      case "union": for (const area of node.areas) push(area); break;
      case "number": case "string": case "boolean": case "error": case "omitted": break;
      case "structuredReference": structuredReferences.push(node); break;
      case "name": { if (!node.qualifier && bound.has(node.name.toUpperCase())) break; const reference = { name: node.name, ...(node.qualifier === undefined ? {} : { qualifier: node.qualifier }) }; names.set(JSON.stringify(reference), reference); break; }
      default: { const exhaustive: never = node; throw new Error(`Unknown formula node: ${String(exhaustive)}`); }
    }
  }
  return { references: [...references.values()], names: [...names.values()], structuredReferences };
}

/** Order static dependencies using an explicit stack. Range references query
 * the sparse formula/spill index; they never enumerate empty worksheet cells. */
export function* planFormulaOrder(input: {
  readonly locations: readonly FormulaLocation[];
  readonly aliases: ReadonlyMap<string, FormulaLocation>;
  readonly references: (location: FormulaLocation) => readonly FormulaReference[];
  readonly resolveSheet: (name: string, current: string) => string | undefined;
  readonly chargeEdge: () => void;
}) {
  let work = 0;
  const checkpoint = () => ++work % 128 === 0;
  const locations = new Map<string, FormulaLocation>();
  for (const location of input.locations) {
    if (checkpoint()) yield;
    locations.set(formulaLocationKey(location), location);
  }
  type Point = { row: number; col: number; target: string };
  const points = new Map<string, Point[]>();
  const direct = new Map<string, string>();
  function addPoint(sheetId: string, row: number, col: number, target: string) {
    if (!locations.has(target)) return;
    let sheet = points.get(sheetId);
    if (!sheet) { sheet = []; points.set(sheetId, sheet); }
    sheet.push({ row, col, target });
    direct.set(formulaLocationKey({ sheetId, row, col }), target);
  }
  for (const [key, location] of locations) {
    if (checkpoint()) yield;
    addPoint(location.sheetId, location.row, location.col, key);
  }
  for (const [key, target] of input.aliases) {
    if (checkpoint()) yield;
    const [sheetId, row, col] = JSON.parse(key) as [string, number, number];
    // A newly authored formula overrides an old spill alias at that coordinate.
    if (!locations.has(key)) addPoint(sheetId, row, col, formulaLocationKey(target));
  }
  for (const sheet of points.values()) sheet.sort((a, b) => a.row - b.row || a.col - b.col);

  function* dependencies(location: FormulaLocation): Generator<void, string[], unknown> {
    const result = new Set<string>();
    function add(target: string) { if (!result.has(target)) { input.chargeEdge(); result.add(target); } }
    for (const reference of input.references(location)) {
      if (checkpoint()) yield;
      const sheetId = reference.sheet === null ? location.sheetId : input.resolveSheet(reference.sheet, location.sheetId);
      if (!sheetId) continue;
      if (reference.top === reference.bottom && reference.left === reference.right) {
        const target = direct.get(formulaLocationKey({ sheetId, row: reference.top, col: reference.left }));
        if (target) add(target);
        continue;
      }
      const sheet = points.get(sheetId) ?? [];
      let low = 0, high = sheet.length;
      while (low < high) { const middle = Math.floor((low + high) / 2); if (sheet[middle].row < reference.top) low = middle + 1; else high = middle; }
      for (let index = low; index < sheet.length && sheet[index].row <= reference.bottom; index++) {
        if (checkpoint()) yield;
        const point = sheet[index];
        if (point.col >= reference.left && point.col <= reference.right) add(point.target);
      }
    }
    return [...result];
  }

  const completed = new Set<string>();
  const active = new Map<string, number>();
  const order: FormulaLocation[] = [];
  type Frame = { key: string; dependencies: string[]; next: number };
  const stack: Frame[] = [];
  function* push(key: string): Generator<void, void, unknown> {
    active.set(key, stack.length);
    stack.push({ key, dependencies: yield* dependencies(locations.get(key)!), next: 0 });
  }
  for (const key of locations.keys()) {
    if (checkpoint()) yield;
    if (completed.has(key)) continue;
    yield* push(key);
    while (stack.length) {
      if (checkpoint()) yield;
      const frame = stack[stack.length - 1];
      if (frame.next < frame.dependencies.length) {
        const dependency = frame.dependencies[frame.next++];
        const cycleStart = active.get(dependency);
        // A syntactic cycle may be behind an unevaluated branch. Leave cycle
        // detection to evaluation, and do not traverse the active path again.
        if (cycleStart === undefined && !completed.has(dependency)) yield* push(dependency);
      } else {
        stack.pop(); active.delete(frame.key); completed.add(frame.key); order.push(locations.get(frame.key)!);
      }
    }
  }
  return { order };
}

/** Inline driver for callers without a host scheduler. */
export function orderFormulas(input: Parameters<typeof planFormulaOrder>[0]) {
  const plan = planFormulaOrder(input);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
