import {beforeEach, expect, it, vi} from "vitest";

vi.mock("../display-format-compiler", async importOriginal => {
  const actual = await importOriginal<typeof import("../display-format-compiler")>();
  return {...actual, compileDisplayFormat: vi.fn(actual.compileDisplayFormat)};
});

beforeEach(() => {vi.resetModules();});

async function fixture() {
  const {formatCellDisplay} = await import("../display-format");
  const {compileDisplayFormat} = await import("../display-format-compiler");
  const compile = vi.mocked(compileDisplayFormat); compile.mockClear();
  const format = (pattern: string) => formatCellDisplay({input: "12.5", value: {kind: "number", value: 12.5}, format: {displayFormat: pattern}});
  return {compile, format};
}

it("reuses trimmed patterns and preserves text and color after eviction", async () => {
  const {compile, format} = await fixture();
  const first = '[Blue]0.00" first"';
  expect(format(first)).toEqual({text: "12.50 first", color: "#0000ff"});
  expect(format(`  ${first}  `)).toEqual({text: "12.50 first", color: "#0000ff"});
  expect(compile).toHaveBeenCalledTimes(1);
  for (let index = 0; index < 128; index++) expect(format(`0.0"${"x".repeat(index + 1)}"`).text).toBe(`12.5${"x".repeat(index + 1)}`);
  expect(format(first)).toEqual({text: "12.50 first", color: "#0000ff"});
  expect(compile).toHaveBeenCalledTimes(130);
});

it("renders oversized patterns without retaining them or evicting ordinary formats", async () => {
  const {compile, format} = await fixture();
  const literal = "x".repeat(4096), long = `0.0"${literal}"`;
  expect(format("0.00").text).toBe("12.50");
  for (let index = 0; index < 2; index++) expect(format(long).text).toBe(`12.5${literal}`);
  expect(compile).toHaveBeenCalledTimes(3);
  expect(format("0.00").text).toBe("12.50");
  expect(compile).toHaveBeenCalledTimes(3);
});
