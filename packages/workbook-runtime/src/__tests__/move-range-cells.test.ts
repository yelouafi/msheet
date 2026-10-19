import {expect, it} from "vitest";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {moveRangeCells as prepareMoveRangeCells} from "../features/move-range-cells";
import {moveCellContent} from "../features/move-cell-content";
import {CellEditor, readStoredCell, storedCells, type CellStore} from "../internal/cell-store";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {AuthoredCell} from "../model/workbook";

function moveRangeCells(...args: [Parameters<typeof prepareMoveRangeCells>[0], string, string,
  Parameters<typeof prepareMoveRangeCells>[3], Parameters<typeof prepareMoveRangeCells>[4], Parameters<typeof prepareMoveRangeCells>[5]]) {
  return prepareMoveRangeCells(...args, {sourceSheetId: args[1], targetSheetId: args[2],
    sourceSheetName: args[0].find(sheet => sheet.id === args[1])?.name ?? "", targetSheetName: args[0].find(sheet => sheet.id === args[2])?.name ?? "",
    sourceLocalNames: [], unresolvedSourceNames: [], shadowedWorkbookNames: [], workbookQualifier: null}, createFormulaFunctionRegistry([], {includeDefaultPacks: false}));
}
const budget = () => createCalculationBudget(resolveCalculationLimits());
const literal = (input: string): AuthoredCell => ({content: {kind: "literal", input, value: input}});
const formula = (formula: string): AuthoredCell => ({content: {kind: "formula", formula}});
const store = (...entries: readonly [number, number, AuthoredCell][]) => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (const [row, col, cell] of entries) editor.set(row, col, cell);
  return editor.finish().cells;
};
const sheet = (id: string, name: string, cells: CellStore<AuthoredCell>) => ({id, name, cells, rows: 1_000_000, cols: 1000});
const read = (cells: CellStore<AuthoredCell>, row: number, col: number) => {
  const result = readStoredCell(cells, row, col); return result.present ? result.value : undefined;
};
const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 2}};

it("moves overlapping cells from the original store, clears blanks and follows absolute references", () => {
  const original = store([0, 0, {...literal("first"), note: {author: "Ada", text: "note"}}],
    [0, 1, {...formula("=A1+$A$1+Z9"), format: {bold: true}}], [0, 3, literal("overwritten")],
    [1, 0, formula("=SUM(A1:C1)+$B$1")]);
  const result = moveRangeCells([sheet("a", "Sheet1", original)], "a", "a", bounds, {row: 0, col: 1}, budget());
  expect(result).toHaveLength(1);
  const moved = result[0].cells;
  expect(read(moved, 0, 0)).toBeUndefined();
  expect(read(moved, 0, 1)).toEqual(read(original, 0, 0));
  expect(read(moved, 0, 2)).toEqual({...formula("=B1+$B$1+Z9"), format: {bold: true}});
  expect(read(moved, 0, 3)).toBeUndefined();
  expect(read(moved, 1, 0)).toEqual(formula("=SUM(B1:D1)+$C$1"));
  expect(read(original, 0, 3)).toEqual(literal("overwritten"));
  expect(read(original, 0, 1)?.content).toEqual(formula("=A1+$A$1+Z9").content);
});

it("moves across sheets, preserves authored metadata and rewrites dependent sheets", () => {
  const movedCell = {...formula("=A1+$B$1+Z9"), format: {italic: true}, note: {author: "Ada", text: "move"},
    hyperlink: {kind: "external" as const, target: "https://example.com"},
    commentThread: {persons: [{id: "p", displayName: "Ada"}], comments: [{id: "c", personId: "p", text: "thread", createdAt: "2024-01-01T00:00:00.000Z"}]}};
  const source = sheet("a", "Input Data", store([0, 0, literal("5")], [0, 1, movedCell], [4, 4, formula("=A1")]));
  const target = sheet("b", "Report", store([2, 2, literal("stale")], [2, 4, literal("clear")], [4, 4, formula("='Input Data'!$B$1")]));
  const other = sheet("c", "Refs", store([0, 0, formula("=SUM('Input Data'!C1:'Input Data'!A1)+Report!C3")]));
  const untouched = sheet("d", "Untouched", store([0, 0, formula("=Z9")], [1, 0, literal("same")]));
  const result = moveRangeCells([source, target, other, untouched], "a", "b", bounds, {row: 2, col: 2}, budget());
  expect(result.map(item => item.sheetId)).toEqual(["a", "b", "c"]);
  const cells = (id: string) => result.find(item => item.sheetId === id)!.cells;
  expect(read(cells("a"), 0, 0)).toBeUndefined();
  expect(read(cells("a"), 0, 1)).toBeUndefined();
  expect(read(cells("a"), 4, 4)).toEqual(formula("=Report!C3"));
  expect(read(cells("b"), 2, 3)).toEqual({...movedCell, content: formula("=C3+$D$3+'Input Data'!Z9").content});
  expect(read(cells("b"), 2, 4)).toBeUndefined();
  expect(read(cells("b"), 4, 4)).toEqual(formula("=$D$3"));
  expect(read(cells("c"), 0, 0)).toEqual(formula("=SUM(Report!E3:C3)+Report!C3"));
  expect(read(source.cells, 0, 1)).toEqual(movedCell);
});

it("rejects partial surviving references without changing any input, but ignores overwritten owners", () => {
  const source = sheet("a", "Sheet1", store([0, 0, literal("source")], [4, 0, formula("=SUM(A1:D1)")]));
  expect(() => moveRangeCells([source], "a", "a", bounds, {row: 2, col: 2}, budget())).toThrow(new TypeError("Cannot move cells because a formula range reference partially intersects the moved range or cannot be safely updated. Where possible, move the complete referenced range together. Other move restrictions may still apply."));
  expect([...storedCells(source.cells)]).toEqual([[0, 0, literal("source")], [4, 0, formula("=SUM(A1:D1)")]]);
  const overwritten = sheet("a", "Sheet1", store([0, 0, literal("source")], [2, 2, formula("=SUM(A1:D1)")]));
  const result = moveRangeCells([overwritten], "a", "a", bounds, {row: 2, col: 2}, budget());
  expect(read(result[0].cells, 2, 2)).toEqual(literal("source"));
});

it("handles reverse overlaps and retains destination cells outside the moved rectangle", () => {
  const original = store([0, 0, literal("overwrite")], [0, 1, literal("one")], [0, 2, literal("two")], [0, 4, literal("keep")]);
  const result = moveRangeCells([sheet("a", "Sheet1", original)], "a", "a",
    {topLeft: {row: 0, col: 1}, bottomRight: {row: 0, col: 3}}, {row: 0, col: 0}, budget());
  expect([...storedCells(result[0].cells)]).toEqual([[0, 0, literal("one")], [0, 1, literal("two")], [0, 4, literal("keep")]]);
});

it("moves internal hyperlink targets on moved cells and on otherwise unchanged literal cells", () => {
  const link: AuthoredCell = {...literal("jump"), hyperlink: {kind: "range", sheetId: "a", display: "Jump", tooltip: "hint",
    range: {sheet: "Input Data", start: {row: 0, col: 2}, end: {row: 0, col: 0}}}};
  const source = sheet("a", "Input Data", store([0, 0, link]));
  const target = sheet("b", "Report", store([5, 0, link], [6, 0, {...literal("named"), hyperlink: {kind: "namedRange", name: "ReportArea"}}]));
  const result = moveRangeCells([source, target], "a", "b", bounds, {row: 2, col: 2}, budget());
  const moved = result.find(item => item.sheetId === "b")!.cells;
  const expected = {...link, hyperlink: {...link.hyperlink, sheetId: "b",
    range: {sheet: "Report", start: {row: 2, col: 4}, end: {row: 2, col: 2}}}};
  expect(read(moved, 2, 2)).toEqual(expected);
  expect(read(moved, 5, 0)).toEqual(expected);
  expect(read(moved, 6, 0)).toEqual(read(target.cells, 6, 0));
  expect(read(source.cells, 0, 0)).toEqual(link);
  const partial = sheet("c", "Refs", store([4, 0, {...literal("jump"), hyperlink: {kind: "range", sheetId: "a",
    range: {start: {row: 0, col: 1}, end: {row: 0, col: 3}}}}]));
  expect(() => moveRangeCells([source, target, partial], "a", "b", bounds, {row: 2, col: 2}, budget())).toThrow(/direct reference partially/);
  expect(read(target.cells, 2, 2)).toBeUndefined();
});

it("moves sparse million-row regions with bounded work and reports only actual net changes", () => {
  const original = store([999_999, 0, literal("last")]);
  const source = sheet("a", "Sheet1", original);
  const range = {topLeft: {row: 0, col: 0}, bottomRight: {row: 999_999, col: 0}};
  const result = moveRangeCells([source], "a", "a", range, {row: 0, col: 1},
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 30, maxMaterializedCells: 2})));
  expect([...storedCells(result[0].cells)]).toEqual([[999_999, 1, literal("last")]]);
  expect(result[0].changes).toHaveLength(2);
  expect(moveRangeCells([source], "a", "a", range, range.topLeft, budget())).toEqual([]);
  expect(read(source.cells, 999_999, 0)).toEqual(literal("last"));
});

it("preserves exact multi-area hyperlink membership and rejects cross-sheet splitting", () => {
  const areas = [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 4, col: 0}, end: {row: 4, col: 0}}];
  const link: AuthoredCell = {...literal("jump"), hyperlink: {kind: "range", sheetId: "a", areas, display: "two cells"}};
  const source = sheet("a", "Sheet1", store([0, 0, literal("move")], [6, 0, link]));
  const result = moveRangeCells([source], "a", "a", bounds, {row: 2, col: 2}, budget());
  expect(read(result[0].cells, 6, 0)?.hyperlink).toEqual({...link.hyperlink, areas: [
    {start: {row: 2, col: 2}, end: {row: 2, col: 2}}, areas[1],
  ]});
  const target = sheet("b", "Sheet2", null);
  expect(() => moveRangeCells([source, target], "a", "b", bounds, {row: 2, col: 2}, budget())).toThrow(/different worksheets/);
  expect(read(source.cells, 6, 0)).toEqual(link);
  const entirelyMoved = sheet("a", "Sheet1", store([6, 0, {...link, hyperlink: {kind: "range", sheetId: "a", areas: [areas[0],
    {start: {row: 0, col: 2}, end: {row: 0, col: 2}}]}}]));
  const moved = moveRangeCells([entirelyMoved, target], "a", "b", bounds, {row: 2, col: 2}, budget());
  expect(read(moved.find(item => item.sheetId === "a")!.cells, 6, 0)?.hyperlink).toEqual({kind: "range", sheetId: "b", areas: [
    {start: {row: 2, col: 2}, end: {row: 2, col: 2}}, {start: {row: 2, col: 4}, end: {row: 2, col: 4}},
  ]});
});

it("rejects invalid geometry, duplicate identities and exhausted preparation work", () => {
  const source = sheet("a", "Sheet1", store([0, 0, literal("source")], [2, 0, formula("=A1")]));
  expect(() => moveRangeCells([source], "a", "missing", bounds, {row: 0, col: 0}, budget())).toThrow(/existing/);
  expect(() => moveRangeCells([source, source], "a", "a", bounds, {row: 0, col: 1}, budget())).toThrow(/unique/);
  expect(() => moveRangeCells([source], "a", "a", bounds, {row: 0, col: 999}, budget())).toThrow(/destination/);
  expect(() => moveRangeCells([source], "a", "a", bounds, {row: 0, col: 1},
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 1})))).toThrow(/maxExpressionSteps/);
  expect([...storedCells(source.cells)]).toEqual([[0, 0, literal("source")], [2, 0, formula("=A1")]]);
});

it("keeps literals, strings and structured references intact while moving ordinary A1 tokens", () => {
  const options = {sourceSheetName: "Sheet1", targetSheetName: "Sheet2", referenceHostSheetName: "Sheet1", outputHostSheetName: "Sheet2",
    sourceStart: {row: 0, col: 0}, sourceEnd: {row: 0, col: 1}, targetStart: {row: 4, col: 4}};
  expect(moveCellContent(formula('=A1&"A1"&Table1[Amount]').content, options, budget())).toEqual(formula('=E5&"A1"&Table1[Amount]').content);
  const content = literal("=A1").content;
  expect(moveCellContent(content, options, budget())).toEqual(content);
  expect(() => moveCellContent(content, {...options, targetStart: {row: Number.MAX_SAFE_INTEGER - 1, col: Number.MAX_SAFE_INTEGER - 1}}, budget())).toThrow(/destination/);
});

it("budgets move expansion per address while bounding input scans and qualified output", () => {
  const options = {sourceSheetName: "Sheet1", targetSheetName: "Sheet2", referenceHostSheetName: "Sheet1", outputHostSheetName: "Sheet2",
    sourceStart: {row: 0, col: 0}, sourceEnd: {row: 0, col: 0}, targetStart: {row: 4, col: 4}};
  const text = "A1".repeat(500), input = `=A1&"${text}"`;
  expect(moveCellContent(formula(input).content, options,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 5_000}))))
    .toEqual(formula(`=E5&"${text}"`).content);
  expect(() => moveCellContent(formula(input).content, options,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 100})))).toThrow(/maxExpressionSteps/);
  const references = `=${Array(500).fill("A1").join("+")}`;
  expect(() => moveCellContent(formula(references).content, options,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 7_000})))).toThrow(/maxExpressionSteps/);
});
