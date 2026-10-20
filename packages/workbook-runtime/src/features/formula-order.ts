import {isCellCoordinate} from "@msheet/core/cell-address";
import type { ASTNode, StructuredReferenceNode } from "@msheet/formula/ast";
import type { CellRef } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import type { FormulaReference, FormulaNameReference } from "../model/formula-program";
import type {Location, LocationKey, LocationCodec} from "../internal/location-codec";

export type FormulaLocation = Location;

export function collectFormulaReferences(ast: Immutable<ASTNode>): readonly FormulaReference[] {
  return collectFormulaDependencies(ast).references;
}

export function collectFormulaDependencies(ast: Immutable<ASTNode>) {
  // Only these nodes keep the AST inside the evaluator. Extension functions,
  // names and reference resolvers may receive mutable nodes and still need a copy.
  let canEvaluateOwnedAst = true;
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
      case "range": canEvaluateOwnedAst = false; add(node.start, node.end); break;
      case "referenceRange": canEvaluateOwnedAst = false; push(node.start); push(node.end); break;
      case "binaryOp": push(node.left); push(node.right); break;
      case "unaryOp": case "postfixOp": push(node.operand); break;
      case "functionCall": {
        canEvaluateOwnedAst = false;
        if (node.functionId === "lambda" && node.args.length) {
          const local = new Set(bound);
          for (const parameter of node.args.slice(0, -1)) if (parameter.type === "name" && !parameter.qualifier) local.add(parameter.name.toUpperCase());
          push(node.args[node.args.length - 1], local);
        } else if (node.functionId === "let" && node.args.length >= 3 && node.args.length % 2 === 1) {
          let local = new Set(bound);
          for (let index = 0; index < node.args.length - 1; index += 2) {
            push(node.args[index + 1], local);
            const label = node.args[index];
            if (label.type === "name" && !label.qualifier) local = new Set([...local, label.name.toUpperCase()]);
          }
          push(node.args[node.args.length - 1], local);
        } else for (const arg of node.args) push(arg);
        break;
      }
      case "call": canEvaluateOwnedAst = false; push(node.callee); for (const arg of node.args) push(arg); break;
      case "arrayConstant": canEvaluateOwnedAst = false; for (const row of node.rows) for (const child of row) push(child); break;
      case "union": canEvaluateOwnedAst = false; for (const area of node.areas) push(area); break;
      case "number": case "string": case "boolean": case "error": case "omitted": break;
      case "structuredReference": canEvaluateOwnedAst = false; structuredReferences.push(node); break;
      case "name": { canEvaluateOwnedAst = false; if (!node.qualifier && bound.has(node.name.toUpperCase())) break; const reference = { name: node.name, ...(node.qualifier === undefined ? {} : { qualifier: node.qualifier }) }; names.set(JSON.stringify(reference), reference); break; }
      default: { const exhaustive: never = node; throw new Error(`Unknown formula node: ${String(exhaustive)}`); }
    }
  }
  return { references: [...references.values()], names: [...names.values()], structuredReferences, canEvaluateOwnedAst };
}

export interface FormulaReferenceCursor {readonly length: number; at(index: number): FormulaReference | undefined}

/** Order static dependencies using an explicit stack. Range references query
 * the sparse formula/spill index; they never enumerate empty worksheet cells. */
export function* planFormulaOrder(input: {
  readonly locationCodec: LocationCodec;
  readonly locations: readonly FormulaLocation[];
  readonly aliases: ReadonlyMap<LocationKey, FormulaLocation>;
  readonly references: (location: FormulaLocation) => readonly FormulaReference[] | FormulaReferenceCursor;
  readonly resolveSheet: (name: string, current: string) => string | undefined;
  readonly chargeEdge: () => void;
  /** Called once per formula; the returned runner wraps every reference lookup
   * and edge charge for that formula so they share one computation budget. */
  readonly beginFormula?: () => <T>(work: () => T) => T;
}) {
  let work = 0;
  const checkpoint = () => ++work % 128 === 0;
  const locations: FormulaLocation[] = [], keys: LocationKey[] = [];
  const direct = new Map<LocationKey, number>();
  type Point = { row: number; col: number; target: number };
  type PointIndex = {rows: Point[]; columns: Point[]};
  let points: Map<string, PointIndex> | undefined, states: Uint8Array | undefined;
  type Frame = { id: number; dependencies: number[]; next: number };
  const stack: Frame[] = [];
  try {
  for (const location of input.locations) {
    if (checkpoint()) yield;
    const key = input.locationCodec.key(location), id = direct.get(key);
    if (id === undefined) {direct.set(key, locations.length); keys.push(key); locations.push(location);}
    else locations[id] = location;
  }
  for (const [key, target] of input.aliases) {
    if (checkpoint()) yield;
    // A newly authored formula overrides an old spill alias at that coordinate.
    const targetKey = input.locationCodec.hasSheet(target.sheetId) ? input.locationCodec.key(target) : undefined, id = targetKey === undefined ? undefined : direct.get(targetKey);
    // A prior alias in the shared lookup must not become an authored target.
    if (!direct.has(key) && id !== undefined && keys[id] === targetKey) direct.set(key, id);
  }
  function* rangePoints() {
    if (points) return points;
    const result = points = new Map<string, PointIndex>();
    for (const [key, target] of direct) {
      if (checkpoint()) yield;
      const location = locations[target];
      let {sheetId, row, col} = location;
      if (key !== keys[target]) ({sheetId, row, col} = input.locationCodec.location(key));
      let sheet = result.get(sheetId);
      if (!sheet) { sheet = {rows: [], columns: []}; result.set(sheetId, sheet); }
      const point = {row, col, target};
      sheet.rows.push(point); sheet.columns.push(point);
    }
    for (const sheet of result.values()) {
      sheet.rows.sort((a, b) => a.row - b.row || a.col - b.col);
      sheet.columns.sort((a, b) => a.col - b.col || a.row - b.row);
    }
    return points;
  }
  function interval(points: readonly Point[], axis: "row" | "col", minimum: number, maximum: number) {
    let low = 0, high = points.length;
    while (low < high) {const middle = Math.floor((low + high) / 2); if (points[middle][axis] < minimum) low = middle + 1; else high = middle;}
    const start = low;
    high = points.length;
    while (low < high) {const middle = Math.floor((low + high) / 2); if (points[middle][axis] <= maximum) low = middle + 1; else high = middle;}
    return {start, end: low};
  }

  function* dependencies(location: FormulaLocation): Generator<void, number[], unknown> {
    const result = new Set<number>();
    const run = input.beginFormula?.() ?? (<T>(work: () => T) => work());
    function add(target: number) { if (!result.has(target)) { run(() => input.chargeEdge()); result.add(target); } }
    const references = run(() => input.references(location));
    for (let index = 0; index < references.length; index++) {
      const reference = Array.isArray(references) ? references[index] : (references as FormulaReferenceCursor).at(index)!;
      if (checkpoint()) yield;
      const sheetId = reference.sheet === null ? location.sheetId : input.resolveSheet(reference.sheet, location.sheetId);
      if (sheetId === undefined || !input.locationCodec.hasSheet(sheetId)
        || !isCellCoordinate(reference.top, reference.left) || !isCellCoordinate(reference.bottom, reference.right)) continue;
      if (reference.top === reference.bottom && reference.left === reference.right) {
        const key = input.locationCodec.key({ sheetId, row: reference.top, col: reference.left });
        const target = direct.get(key);
        if (target !== undefined) add(target);
        continue;
      }
      const sheet = (yield* rangePoints()).get(sheetId);
      if (!sheet) continue;
      const rows = interval(sheet.rows, "row", reference.top, reference.bottom);
      const columns = interval(sheet.columns, "col", reference.left, reference.right);
      if (columns.end - columns.start < rows.end - rows.start) {
        // Query the narrower axis, then retain row/column dependency order.
        // Disjoint columns must not scan every formula in the row interval.
        const matches: Point[] = [];
        for (let index = columns.start; index < columns.end; index++) {
          if (checkpoint()) yield;
          const point = sheet.columns[index];
          if (point.row >= reference.top && point.row <= reference.bottom) matches.push(point);
        }
        matches.sort((a, b) => a.row - b.row || a.col - b.col);
        for (const point of matches) {if (checkpoint()) yield; add(point.target);}
      } else for (let index = rows.start; index < rows.end; index++) {
        if (checkpoint()) yield;
        const point = sheet.rows[index];
        if (point.col >= reference.left && point.col <= reference.right) add(point.target);
      }
    }
    return [...result];
  }

  // IDs and traversal marks are local to this plan: unseen, active, completed.
  states = new Uint8Array(locations.length);
  const order: FormulaLocation[] = [];
  function* push(id: number): Generator<void, void, unknown> {
    states![id] = 1;
    stack.push({ id, dependencies: yield* dependencies(locations[id]), next: 0 });
  }
  for (let id = 0; id < locations.length; id++) {
    if (checkpoint()) yield;
    if (states[id] === 2) continue;
    yield* push(id);
    while (stack.length) {
      if (checkpoint()) yield;
      const frame = stack[stack.length - 1];
      if (frame.next < frame.dependencies.length) {
        const dependency = frame.dependencies[frame.next++];
        // A syntactic cycle may be behind an unevaluated branch. Leave cycle
        // detection to evaluation, and do not traverse the active path again.
        if (states[dependency] === 0) yield* push(dependency);
      } else {
        stack.pop(); states[frame.id] = 2; order.push(locations[frame.id]);
      }
    }
  }
  return { order };
  } finally {
    locations.length = 0; keys.length = 0; stack.length = 0;
    direct.clear(); points?.clear(); points = undefined; states = undefined;
  }
}

/** Inline driver for callers without a host scheduler. */
export function orderFormulas(input: Parameters<typeof planFormulaOrder>[0]) {
  const plan = planFormulaOrder(input);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
