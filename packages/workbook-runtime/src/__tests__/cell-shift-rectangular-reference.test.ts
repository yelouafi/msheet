import {expect, it} from "vitest";
import {CellShift} from "../internal/cell-shift";
import {validateCellShiftRectangularReference} from "../features/cell-shift-rectangular-reference";

it.each(["row", "col"] as const)("rejects only affected partial deletion rectangles along %s", axis => {
  const range = (r1: number, c1: number, r2: number, c2: number) => axis === "row"
    ? {start: {row: r1, col: c1}, end: {row: r2, col: c2}}
    : {start: {row: c1, col: r1}, end: {row: c2, col: r2}};
  const input = [
    {range: range(0, 0, 2, 0), rejected: false}, // outside lane
    {range: range(0, 0, 0, 1), rejected: false}, // before deletion
    {range: range(0, 1, 2, 1), rejected: false}, // contained
    {range: range(1, 1, 1, 1), rejected: false}, // completely deleted
    {range: range(0, 0, 2, 1), rejected: true},
    {range: range(2, 1, 0, 0), rejected: true}, // reversed endpoints
  ];
  for (const kind of ["insert", "delete"] as const) for (const item of input) {
    const check = () => validateCellShiftRectangularReference(item.range, new CellShift(kind, axis, 8, 1, 1, 1, 1));
    if (kind === "delete" && item.rejected) expect(check).toThrow("split a rectangular reference");
    else expect(check).not.toThrow();
  }
});
