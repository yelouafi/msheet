import type {CellValue} from "@msheet/core/types";

// Excel 16.114.1 loc7/loc8/loc9, 2026-11-04 (every row probed; loc9 covers the SWITCH blank rows). Shared literal oracles for = and SWITCH.
export const comparisonEqualityCases: readonly [CellValue | number, CellValue | number, boolean, string][] = [
  ["2.5", 2.5, false, "miss"], [2.5, "2.5", false, "miss"],
  ["2,5", 2.5, false, "miss"], [2.5, "2,5", false, "miss"],
  [true, 1, false, "miss"], [false, 0, false, "miss"], [0, false, false, "miss"],
  ["", 0, false, "miss"], ["TRUE", true, false, "miss"],
  ["a", "A", true, "hit"], [2.5, 2.5, true, "hit"],
  [null, 0, true, "hit"], [null, "", true, "miss"], ["", null, true, "miss"],
  [null, false, true, "miss"], [null, null, true, "hit"],
];
