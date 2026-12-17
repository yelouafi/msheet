import type { CellData } from "./cell";
import type { Worksheet } from "@msheet/core/types";

/** Compile-time accounting: new domain fields require an ownership decision. */
export const CELL_FIELD_OWNERSHIP = {
  richText: "content",
  input: "content",
  source: "content",
  value: "literal-or-calculated",
  spill: "calculated",
  formulaHyperlinkTarget: "calculated",
  format: "authored",
  hyperlink: "authored",
  note: "authored",
  commentThread: "authored",
} as const satisfies Record<keyof CellData, "content" | "literal-or-calculated" | "calculated" | "authored">;

export const SHEET_FIELD_OWNERSHIP = {
  id: "authored",
  name: "authored",
  visibility: "authored",
  showGridlines: "authored",
  showZeros: "authored",
  zoom: "authored",
  tabColor: "authored",
  gridRows: "authored",
  gridCols: "authored",
  cells: "cell-store",
  borderEdges: "authored",
  merges: "authored",
  rowFormats: "authored",
  columnFormats: "authored",
  columnWidths: "authored",
  defaultRowHeight: "authored",
  rowHeights: "authored",
  hiddenColumns: "authored",
  hiddenRows: "authored",
  filteredRows: "derived",
  rowGroups: "authored",
  columnGroups: "authored",
  frozenRows: "authored",
  frozenColumns: "authored",
  filters: "authored",
  conditionalFormats: "authored",
  dataValidationRules: "authored",
  printSettings: "authored",
  protection: "authored",
} as const satisfies Record<keyof Worksheet, "authored" | "derived" | "cell-store">;
