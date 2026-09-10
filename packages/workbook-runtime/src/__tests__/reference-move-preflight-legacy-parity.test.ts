import {expect, expectTypeOf, it} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";
import type {ChartSheetObjectSpec} from "../model/chart";
import type {CommandRejection} from "../command-rejection";
const source = "sheet-1", target = "sheet-2", refs = "sheet-3";
const move = {kind: "range.move" as const, sourceSheetId: source, targetSheetId: target,
  sourceRange: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, targetStart: {row: 4, col: 3}};
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 100, cols: 50}, () => {});
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});};
  await commit({kind: "sheet.rename", sheetId: source, name: "Source"});
  await commit({kind: "sheet.create", name: "Target"}); await commit({kind: "sheet.create", name: "Refs"});
  await commit({kind: "cells.write", sheetId: refs, writes: [{row: 0, col: 0, input: "=Source!A1"}]});
  return {runtime, commit};
}
it.each(["table", "filter", "merge"] as const)("rejects the original %s intersection before changing any reference", async kind => {
  const f = await fixture();
  if (kind === "table") await f.commit({kind: "table.create", sheetId: source, name: "Table1", start: {row: 1, col: 1}, end: {row: 3, col: 3}, hasHeaders: true});
  else if (kind === "filter") await f.commit({kind: "filter.set", target: {kind: "range", sheetId: source}, range: {start: {row: 0, col: 1}, end: {row: 5, col: 2}}, hasHeaders: true, criteria: {}});
  else await f.commit({kind: "cells.merge", sheetId: source, range: {start: {row: 0, col: 1}, end: {row: 0, col: 2}}, mode: "all", coveredContent: "discard"});
  const before = f.runtime.snapshot(); let publications = 0; f.runtime.subscribe(() => publications++);
  expect(await f.runtime.execute(move)).toMatchObject({status: "rejected", code: "invalidRangeMove", message: expect.stringMatching(kind === "filter" ? /filter/ : kind === "merge" ? /merged/ : /table/)});
  expect(f.runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  expect(before.cell(refs, {row: 0, col: 0})?.input).toBe("=Source!A1");
});
const partial = {sheetId: source, range: {start: {row: 0, col: 0}, end: {row: 1, col: 2}}};
const chartCases = [
  {path: "source", chart: {source: {kind: "range", orientation: "columns", ...partial}}},
  {path: "categorySource", chart: {categorySource: partial}},
  {path: "series[0].valuesSource", chart: {series: [{valuesSource: partial}]}},
  {path: "series[0].xValuesSource", chart: {series: [{xValuesSource: partial}]}},
  {path: "series[0].bubbleSizeSource", chart: {series: [{bubbleSizeSource: partial}]}},
] satisfies {path: string; chart: ChartSheetObjectSpec}[];
it.each([source, target].flatMap(targetSheetId => chartCases.map(entry => ({...entry, targetSheetId}))))(
  "identifies partial chart $path for destination $targetSheetId without publishing", async ({chart, path, targetSheetId}) => {
    const f = await fixture();
    await f.commit({kind: "chart.create", definition: {sheetId: refs, name: "Partial chart owner", zIndex: 0,
      anchor: {cell: {row: 10, col: 10}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "bubble", ...chart}}});
    const objectId = f.runtime.snapshot().objects(refs)[0].id;
    const before = f.runtime.snapshot(); let publications = 0; f.runtime.subscribe(() => publications++);
    const rejected = await f.runtime.execute({...move, targetSheetId});
    expect(rejected).toEqual({status: "rejected", code: "invalidRangeMove", message: "A direct reference partially intersects the moved range.",
      owner: {kind: "partialReference", sheetId: refs, id: `${objectId}:${path}`}});
    expect(f.runtime.snapshot()).toBe(before); expect(publications).toBe(0);
    expect(before.cell(refs, {row: 0, col: 0})?.input).toBe("=Source!A1");
    expect(Object.isFrozen(rejected)).toBe(true);
    if (rejected.status !== "rejected" || !rejected.owner) throw Error("Expected owner diagnostic");
    expect(Object.isFrozen(rejected.owner)).toBe(true);
  },
);
it("reports a missing source through the typed rejection without changing the workbook", async () => {
  const f = await fixture(), before = f.runtime.snapshot();
  const result = await f.runtime.execute({...move, sourceSheetId: "missing"});
  expect(result).toEqual({status: "rejected", code: "invalidRangeMove", message: "Range move requires existing source and destination worksheets."});
  if (result.status !== "rejected") throw Error("Expected rejection");
  expectTypeOf(result).toMatchTypeOf<CommandRejection>();
  expect(f.runtime.snapshot()).toBe(before);
});
