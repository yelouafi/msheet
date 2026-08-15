import { describe, it, expect } from "vitest";
import { extractDependencies, topologicalSort } from "../../dependency-graph";
import { tokenize } from "@msheet/formula/tokenizer";
import { parse } from "@msheet/formula-language";

function deps(
  formula: string,
  sheet = "Sheet1",
  namedDeps: Record<string, string[]> = {},
): Set<string> {
  const ast = parse(tokenize(formula));
  return extractDependencies(ast, sheet, {
    resolveDefinedName(name) {
      return namedDeps[name.trim().toUpperCase()] ?? [];
    },
  });
}

describe("extractDependencies", () => {
  it("extracts single cell reference", () => {
    const result = deps("A1 + 1");
    expect(result).toEqual(new Set(["Sheet1!0,0"]));
  });

  it("extracts multiple cell references", () => {
    const result = deps("A1 + B1");
    expect(result).toEqual(new Set(["Sheet1!0,0", "Sheet1!0,1"]));
  });

  it("extracts range references", () => {
    const result = deps("SUM(A1:A3)");
    expect(result).toEqual(new Set(["Sheet1!0,0", "Sheet1!1,0", "Sheet1!2,0"]));
  });

  it("extracts cross-sheet references", () => {
    const result = deps("Sheet2!A1");
    expect(result).toEqual(new Set(["Sheet2!0,0"]));
  });

  it("returns empty set for literals", () => {
    expect(deps("42")).toEqual(new Set());
    expect(deps('"hello"')).toEqual(new Set());
  });

  it("extracts deps from nested function calls", () => {
    const result = deps("SUM(A1:A3) + IF(B1 > 0, B1, C1)");
    expect(result).toContain("Sheet1!0,0");
    expect(result).toContain("Sheet1!0,1");
    expect(result).toContain("Sheet1!0,2");
  });

  it("expands workbook-scoped named ranges into their referenced cells", () => {
    const result = deps("SUM(Sales)", "Sheet1", {
      SALES: ["sheet_1!0,0", "sheet_1!1,0", "sheet_1!2,0"],
    });
    expect(result).toEqual(new Set(["sheet_1!0,0", "sheet_1!1,0", "sheet_1!2,0"]));
  });

  it("does not treat lambda parameters as workbook-scoped named ranges", () => {
    const result = deps("MAP(A1:A2,LAMBDA(Sales,Sales*2))", "Sheet1", {
      SALES: ["sheet_9!9,9"],
    });
    expect(result).toEqual(new Set(["Sheet1!0,0", "Sheet1!1,0"]));
  });
});

describe("topologicalSort", () => {
  it("sorts a simple chain", () => {
    // A1 depends on B1, B1 depends on C1
    const graph = new Map<string, Set<string>>();
    graph.set("s!0,0", new Set(["s!0,1"])); // A1 -> B1
    graph.set("s!0,1", new Set(["s!0,2"])); // B1 -> C1
    graph.set("s!0,2", new Set());           // C1 -> nothing

    const { sorted, cycles } = topologicalSort(graph);
    expect(cycles.size).toBe(0);
    const idxA = sorted.indexOf("s!0,0");
    const idxB = sorted.indexOf("s!0,1");
    const idxC = sorted.indexOf("s!0,2");
    expect(idxC).toBeLessThan(idxB);
    expect(idxB).toBeLessThan(idxA);
  });

  it("sorts a diamond dependency", () => {
    // A depends on B and C, both B and C depend on D
    const graph = new Map<string, Set<string>>();
    graph.set("s!0,0", new Set(["s!0,1", "s!0,2"]));
    graph.set("s!0,1", new Set(["s!0,3"]));
    graph.set("s!0,2", new Set(["s!0,3"]));
    graph.set("s!0,3", new Set());

    const { sorted, cycles } = topologicalSort(graph);
    expect(cycles.size).toBe(0);
    const idxD = sorted.indexOf("s!0,3");
    const idxA = sorted.indexOf("s!0,0");
    expect(idxD).toBeLessThan(idxA);
  });

  it("detects simple cycle", () => {
    // A depends on B, B depends on A
    const graph = new Map<string, Set<string>>();
    graph.set("s!0,0", new Set(["s!0,1"]));
    graph.set("s!0,1", new Set(["s!0,0"]));

    const { cycles } = topologicalSort(graph);
    expect(cycles.size).toBe(2);
    expect(cycles.has("s!0,0")).toBe(true);
    expect(cycles.has("s!0,1")).toBe(true);
  });

  it("detects self-reference", () => {
    const graph = new Map<string, Set<string>>();
    graph.set("s!0,0", new Set(["s!0,0"]));

    const { cycles } = topologicalSort(graph);
    expect(cycles.size).toBe(1);
    expect(cycles.has("s!0,0")).toBe(true);
  });

  it("handles mixed: some in cycle, some not", () => {
    // C depends on nothing, A depends on B, B depends on A
    const graph = new Map<string, Set<string>>();
    graph.set("s!0,0", new Set(["s!0,1"]));
    graph.set("s!0,1", new Set(["s!0,0"]));
    graph.set("s!0,2", new Set());

    const { sorted, cycles } = topologicalSort(graph);
    expect(cycles.size).toBe(2);
    expect(sorted).toContain("s!0,2");
    expect(sorted).not.toContain("s!0,0");
    expect(sorted).not.toContain("s!0,1");
  });
});
