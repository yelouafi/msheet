import type { ASTNode } from "@msheet/formula/ast";
import type { CellCoord } from "@msheet/core/types";
import { cellKey, parseSheetCellKey, sheetCellKey } from "@msheet/core/cell-address";

interface DependencyExtractionOptions {
  resolveDefinedName?: (
    name: string,
    qualifier?: string,
  ) => Iterable<string> | null | undefined;
  resolveStructuredReference?: (
    reference: Extract<ASTNode, { type: "structuredReference" }>,
    currentSheet: string,
    currentCell: CellCoord | undefined,
  ) => Iterable<string> | null | undefined;
  currentCell?: CellCoord | undefined;
}

/**
 * Extract all cell dependencies from an AST node.
 * Returns a set of sheet-qualified cell keys: "sheetId!row,col"
 */
export function extractDependencies(
  ast: ASTNode,
  currentSheet: string,
  options: DependencyExtractionOptions = {},
): Set<string> {
  const deps = new Set<string>();
  walk(ast, currentSheet, deps, options, new Set());
  return deps;
}

function walk(
  node: ASTNode,
  currentSheet: string,
  deps: Set<string>,
  options: DependencyExtractionOptions,
  scopedNames: ReadonlySet<string>,
): void {
  switch (node.type) {
    case "cellRef": {
      const sheet = node.ref.sheet ?? currentSheet;
      deps.add(sheetCellKey(sheet, node.ref.row, node.ref.col));
      break;
    }
    case "range": {
      const sheet = node.start.sheet ?? currentSheet;
      const minRow = Math.min(node.start.row, node.end.row);
      const maxRow = Math.max(node.start.row, node.end.row);
      const minCol = Math.min(node.start.col, node.end.col);
      const maxCol = Math.max(node.start.col, node.end.col);
      for (let r = minRow; r <= maxRow; r++) {
        for (let c = minCol; c <= maxCol; c++) {
          deps.add(sheetCellKey(sheet, r, c));
        }
      }
      break;
    }
    case "referenceRange": {
      const sheet = node.start.sheet ?? currentSheet;
      deps.add(sheetCellKey(sheet, node.start.row, node.start.col));
      walk(node.end, currentSheet, deps, options, scopedNames);
      break;
    }
    case "binaryOp":
      walk(node.left, currentSheet, deps, options, scopedNames);
      walk(node.right, currentSheet, deps, options, scopedNames);
      break;
    case "unaryOp":
      walk(node.operand, currentSheet, deps, options, scopedNames);
      break;
    case "postfixOp":
      walk(node.operand, currentSheet, deps, options, scopedNames);
      break;
    case "functionCall":
      if (node.functionId === "lambda" && node.args.length > 0) {
        const lambdaScope = new Set(scopedNames);
        for (const param of node.args.slice(0, -1)) {
          if (param.type !== "name") continue;
          lambdaScope.add(param.name.trim().toUpperCase());
        }
        walk(node.args[node.args.length - 1]!, currentSheet, deps, options, lambdaScope);
        break;
      }
      for (const arg of node.args) {
        walk(arg, currentSheet, deps, options, scopedNames);
      }
      break;
    case "call":
      walk(node.callee, currentSheet, deps, options, scopedNames);
      for (const arg of node.args) {
        walk(arg, currentSheet, deps, options, scopedNames);
      }
      break;
    case "name":
      if (!node.qualifier && scopedNames.has(node.name.trim().toUpperCase())) break;
      for (const dep of options.resolveDefinedName?.(node.name, node.qualifier) ?? []) {
        deps.add(dep);
      }
      break;
    case "structuredReference":
      for (const dep of options.resolveStructuredReference?.(
        node,
        currentSheet,
        options.currentCell,
      ) ?? []) {
        deps.add(dep);
      }
      break;
    // Literals have no dependencies
    case "number":
    case "string":
    case "boolean":
    case "omitted":
    case "error":
      break;
    case "arrayConstant":
      for (const row of node.rows) {
        for (const element of row) {
          walk(element, currentSheet, deps, options, scopedNames);
        }
      }
      break;
    case "union":
      for (const area of node.areas) {
        walk(area, currentSheet, deps, options, scopedNames);
      }
      break;
  }
}

/**
 * Topological sort using Kahn's algorithm.
 *
 * @param graph Map from cell key to the set of cells it depends on.
 * @returns sorted: evaluation order (dependencies first), cycles: cells in circular references.
 */
export function topologicalSort(
  graph: Map<string, Set<string>>,
): { sorted: string[]; cycles: Set<string> } {
  // Build adjacency list and in-degree count
  // Edge: dependency -> dependent (if A depends on B, edge is B -> A)
  const dependents = new Map<string, Set<string>>();
  const inDegree = new Map<string, number>();

  // Initialize all nodes
  for (const node of graph.keys()) {
    if (!dependents.has(node)) dependents.set(node, new Set());
    if (!inDegree.has(node)) inDegree.set(node, 0);
  }

  // Build edges
  for (const [node, deps] of graph) {
    let degree = 0;
    for (const dep of deps) {
      // Only count edges to nodes that are in the graph (have formulas)
      if (graph.has(dep)) {
        if (!dependents.has(dep)) dependents.set(dep, new Set());
        dependents.get(dep)!.add(node);
        degree++;
      }
    }
    inDegree.set(node, degree);
  }

  // BFS from nodes with in-degree 0
  const queue: string[] = [];
  for (const [node, degree] of inDegree) {
    if (degree === 0) queue.push(node);
  }

  const sorted: string[] = [];
  for (let index = 0; index < queue.length; index++) {
    const node = queue[index];
    sorted.push(node);
    const deps = dependents.get(node);
    if (deps) {
      for (const dependent of deps) {
        const newDegree = inDegree.get(dependent)! - 1;
        inDegree.set(dependent, newDegree);
        if (newDegree === 0) queue.push(dependent);
      }
    }
  }

  // Any remaining nodes with non-zero in-degree are in cycles
  const cycles = new Set<string>();
  for (const [node, degree] of inDegree) {
    if (degree > 0) cycles.add(node);
  }

  return { sorted, cycles };
}

/**
 * Build the full dependency graph from all sheets.
 * Returns a map from sheet-qualified cell key to its dependencies.
 */
export function buildDependencyGraph(
  formulas: Record<string, Record<string, ASTNode>>,
  _sheets: Record<string, unknown>,
  sheetIdToName: Record<string, string>,
  sheetNameToId: Record<string, string>,
): Map<string, Set<string>> {
  const graph = new Map<string, Set<string>>();

  for (const [sheetId, sheetFormulas] of Object.entries(formulas)) {
    const sheetName = sheetIdToName[sheetId];
    for (const [key, formula] of Object.entries(sheetFormulas)) {
      const qualifiedKey = `${sheetId}!${key}`;
      const rawDeps = extractDependencies(formula, sheetName);
      const deps = new Set<string>();
      for (const dep of rawDeps) {
        const [depSheet, depCoord] = parseSheetCellKey(dep);
        const depSheetId = sheetNameToId[depSheet] ?? depSheet;
        deps.add(`${depSheetId}!${depCoord}`);
      }
      graph.set(qualifiedKey, deps);
    }
  }

  return graph;
}

export { cellKey, parseSheetCellKey, sheetCellKey };
