import {expect, it} from "vitest";
import {validateDocumentMergeOverlap} from "../features/document-merge-overlap";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
function fixture() {
  return Array.from({length: 64}, (_, index) => {
    const row = Math.floor(index / 8) * 3, col = index % 8 * 3;
    return {start: {row, col}, end: {row: row + 1, col: col + 1}};
  });
}
it("matches a cell-occupancy oracle for indexed adjacent nested and crossing ranges", () => {
  for (let trial = 0; trial < 80; trial++) {
    const ranges = fixture();
    if (trial % 4 === 1) ranges[trial % 64].end.row += 2;
    if (trial % 4 === 2) ranges[trial % 64].end.col += 2;
    if (trial % 4 === 3) ranges.push({start: {row: 1, col: 1}, end: {row: 20, col: 20}});
    const occupied = new Set<string>(); let overlap = false;
    for (const range of ranges) for (let row = range.start.row; row <= range.end.row; row++)
      for (let col = range.start.col; col <= range.end.col; col++) {
        const key = `${row},${col}`; overlap ||= occupied.has(key); occupied.add(key);
      }
    if (overlap) expect(() => validateDocumentMergeOverlap(ranges, budget())).toThrow("overlap");
    else expect(() => validateDocumentMergeOverlap(ranges, budget())).not.toThrow();
  }
});
it("charges index storage traversal and sorting without mutating ranges on exhaustion", () => {
  const ranges = fixture(), before = JSON.stringify(ranges);
  for (const options of [{maxMaterializedCells: 1}, {maxCellReads: 1}, {maxDependencyEdges: 1}]) {
    expect(() => validateDocumentMergeOverlap(ranges, budget(options))).toThrow(Object.keys(options)[0]);
    expect(JSON.stringify(ranges)).toBe(before);
  }
});
