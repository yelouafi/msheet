import {afterAll, bench, expect} from "vitest";
import {compileDisplayFormat} from "../src/display-format-compiler";

const failures: unknown[] = [];
function checkedBench(name: string, run: () => void) {
  bench(name, () => {try {run();} catch (error) {failures.push(error); throw error;}});
}

function pattern(index: number) {
  return `[$€-407]#,##0.${"0".repeat((index % 4) + 1)};[Blue]-0.${"0".repeat((index % 3) + 1)};[Green]0;[Red]@`;
}
function verifyPatterns() {
  const patterns = new Set<string>();
  for (let index = 0; index < 12; index++) {
    const value = pattern(index); patterns.add(value);
    const compiled = compileDisplayFormat(value);
    expect(compiled.pattern).toBe(value);
    expect(compiled.sections.map(section => section.kind)).toEqual(["number", "number", "number", "text"]);
    expect(compiled.sections.map(section => section.color)).toEqual([undefined, "Blue", "Green", "Red"]);
    expect(compiled.sections.map(section => section.raw)).toEqual(value.split(";"));
  }
  expect(patterns.size).toBe(12);
}
verifyPatterns();
let compileCounter = 0, sink = 0;
checkedBench("compileDisplayFormat rotating 12 patterns", () => {
  sink += compileDisplayFormat(pattern(compileCounter++)).sections[0]?.kind.length ?? 0;
});
afterAll(() => {
  if (failures.length) throw failures[0];
  verifyPatterns(); expect(sink).toBeGreaterThan(0);
});
