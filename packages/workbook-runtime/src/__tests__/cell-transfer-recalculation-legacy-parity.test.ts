import {expect, it} from "vitest";
import type {CellData} from "@msheet/core/types";
import {createCellTransferRecord} from "../features/cell-transfer-record";
import {readCandidateCell} from "../features/candidate-cell";
import {CellEditor} from "../internal/cell-store";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {AuthoredCell, CalculatedCell} from "../model/workbook";
import {prepareRowCellPermutation} from "../features/row-cell-permutation";
import {prepareCellShiftPositions} from "../features/cell-shift-positions";
import {CellShift} from "../internal/cell-shift";
import {retainClearedCellFormats} from "../features/clear-content";
import {prepareClearCellMetadata} from "../features/clear-cell-metadata";
const budget = () => createCalculationBudget(resolveCalculationLimits());
function createRichCell(): CellData {
  const personId = "11111111-1111-4111-8111-111111111111";
  return {
    input: "=A1",
    value: { kind: "number", value: 42 },
    source: { kind: "formula" },
    format: {
      bold: true,
      locked: false,
      hiddenFormula: true,
      iconSet: { iconSet: "3Arrows", iconIndex: 2, showValue: false },
    },
    spill: { kind: "child", anchor: { row: 0, col: 0 } },
    hyperlink: {
      kind: "range",
      sheetId: "sheet-2",
      range: {
        start: { row: 2, col: 3 },
        end: { row: 4, col: 5 },
      },
    },
    note: { author: "Ada", text: "Review" },
    commentThread: {
      persons: [{ id: personId, displayName: "Reviewer" }],
      comments: [{
        id: "22222222-2222-4222-8222-222222222222",
        personId,
        createdAt: "2026-08-22T10:00:00.000Z",
        text: "Looks good",
      }],
    },
  };
}


function store<T>(value: T, row = 0) {
  const editor = new CellEditor<T>(null); editor.set(row, 0, value); return editor.finish().cells;
}
it("applies copied metadata to a recalculated base without copying spill", () => {
  const source = createRichCell();
  const authored = createCellTransferRecord({operation: "copy", source: {...source, content: {kind: "formula", formula: source.input}},
    destination: undefined, content: {kind: "formula", formula: "=B2"}});
  const applied = readCandidateCell({cells: store(authored), calculated: store<CalculatedCell>({value: {kind: "number", value: 84}})},
    0, 0, createCalculationBudget(resolveCalculationLimits()));
  expect(applied).toMatchObject({input: "=B2", value: {kind: "number", value: 84}, source: {kind: "formula"},
    format: source.format, hyperlink: source.hyperlink, note: source.note, commentThread: source.commentThread});
  expect(applied?.spill).toBeUndefined();
});
it("preserves fill, sort, structural, and clear field semantics across their owners", () => {
  const source = createRichCell(), preserved = createRichCell();
  preserved.hyperlink = {kind: "external", target: "https://example.com/destination"};
  preserved.note = {author: "Grace", text: "destination note"}; preserved.commentThread = undefined;
  const content = {kind: "formula" as const, formula: source.input};
  const authored = createCellTransferRecord({operation: "copy", source: {...source, content}, destination: undefined, content});
  const generated = {input: "43", value: {kind: "number" as const, value: 43}, source: {kind: "number" as const, fractionDigits: 0, isPercent: false}};
  const filled = createCellTransferRecord({operation: "fillSeries", source: authored, destination: {...preserved, content}, content: {kind: "literal", ...generated}});
  const filledCell = readCandidateCell({cells: store(filled), calculated: null}, 0, 0, budget());
  expect(filledCell).toEqual({...generated, format: source.format, hyperlink: preserved.hyperlink, note: preserved.note});
  expect(filledCell?.spill).toBeUndefined(); expect(filledCell?.commentThread).toBeUndefined();

  const sourceCells = store(authored);
  const sorted = prepareRowCellPermutation(sourceCells, {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 0}}, [1, 0], budget());
  const sortedCell = readCandidateCell({cells: sorted.cells, calculated: store<CalculatedCell>({value: {kind: "number", value: 84}}, 1)}, 1, 0, budget());
  expect(sortedCell).toEqual({...source, input: "=A2", value: {kind: "number", value: 84}, source: {kind: "formula"}, spill: undefined});

  const originalResult: CalculatedCell = {value: {kind: "number", value: 42}, spill: {kind: "child", anchor: {row: 0, col: 0}}};
  const moved = prepareCellShiftPositions(sourceCells, new CellShift("insert", "row", 8, 0, 1, 0, 0), budget());
  expect(readCandidateCell({cells: moved.cells, calculated: store(originalResult, 1)}, 1, 0, budget())).toEqual(source);

  const cleared = retainClearedCellFormats(sourceCells, null, [{row: 0, col: 0, input: ""}], budget());
  expect(readCandidateCell({cells: cleared, calculated: null}, 0, 0, budget())).toEqual({input: "", value: null, format: source.format});
  const unformatted = prepareClearCellMetadata({cells: sourceCells}, [{row: 0, col: 0}], "formatting", budget());
  expect(readCandidateCell({cells: unformatted.cells, calculated: store(originalResult)}, 0, 0, budget())).toEqual({...source, format: undefined});
  const empty = prepareClearCellMetadata({cells: cleared}, [{row: 0, col: 0}], "all", budget());
  expect(readCandidateCell({cells: empty.cells, calculated: null}, 0, 0, budget()) ?? {input: "", value: null}).toEqual({input: "", value: null});
  // Ownership projections operate on authored records; spill permission checks
  // remain the responsibility of full command preparation.
  const expectedFields: (keyof AuthoredCell)[] = ["content", "format", "hyperlink", "note", "commentThread"];
  expect(Object.keys(authored).sort()).toEqual(expectedFields.sort());
});
