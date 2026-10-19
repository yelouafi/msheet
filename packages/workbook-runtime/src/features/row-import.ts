import {isFormulaInput} from "@msheet/formula-language";
import type {CalculationBudget} from "../model/calculation-limits";
import type {CommandRejection} from "../command-rejection";
import type {CellInputWrite} from "./cell-input";

export interface WorkbookRowImportOptions {
  /** When supplied, covers every source column. Text always stays literal. */
  readonly columnTypes?: readonly ("automatic" | "text")[];
  /** Off by default, independently of automatic scalar interpretation. */
  readonly importFormulas?: boolean;
}

/** Interpret captured file fields only at command preparation, using the normal
 * literal-text write path. The caller retains atomic sheet creation/history. */
export function* planImportedRows(rows: readonly (readonly string[])[], options: WorkbookRowImportOptions | undefined, budget: CalculationBudget) {
  const invalid = (message: string): CommandRejection => ({status: "rejected", code: "invalidSheetRows", message});
  if (!Array.isArray(rows)) return invalid("Expected rows of cell input text.");
  if (options !== undefined && (!options || typeof options !== "object" || Array.isArray(options)
    || Object.keys(options).some(key => key !== "columnTypes" && key !== "importFormulas")
    || options.importFormulas !== undefined && typeof options.importFormulas !== "boolean"
    || options.columnTypes !== undefined && !Array.isArray(options.columnTypes)))
    return invalid("Invalid row import options.");
  const types = options?.columnTypes;
  if (types) for (const type of types) if (type !== "automatic" && type !== "text") return invalid("Invalid import column type.");
  const writes: CellInputWrite[] = [];
  let columns = 0, work = 0;
  for (let row = 0; row < rows.length; row++) {
    const fields = rows[row];
    if (!Array.isArray(fields)) return invalid("Expected rows of cell input text.");
    budget.charge("maxMaterializedCells", Math.max(1, fields.length));
    columns = Math.max(columns, fields.length);
    if (++work >= 128) {work = 0; yield;}
    for (let col = 0; col < fields.length; col++) {
      const input = fields[col];
      if (typeof input !== "string") return invalid("Expected rows of cell input text.");
      const text = types?.[col] === "text" || input.startsWith("'")
        || options?.importFormulas !== true && isFormulaInput(input);
      if (input !== "") writes.push({row, col, input, ...(text ? {interpretation: "text" as const} : {})});
      if (++work >= 128) {work = 0; yield;}
    }
  }
  if (types && types.length !== columns) return invalid("Import column types must cover every source column.");
  return {status: "prepared" as const, writes, cols: Math.max(1, columns)};
}
