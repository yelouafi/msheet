import type { WorkbookCommand } from "../commands";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CommandRejection } from "../command-rejection";

/** Definition edits change ownership or spreadsheet behavior. Cell-format,
 * sort and AutoFilter permissions do not grant this authority. Root supplies
 * only owner/permission queries, never the table or workbook aggregate. */
export function checkDefinitionCommandProtection(command: Immutable<WorkbookCommand>, queries: {
  isProtected(sheetId: string): boolean;
  tableSheetId(tableId: string): string | undefined;
}, budget: CalculationBudget): CommandRejection | undefined {
  const denied = (): CommandRejection => ({status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit changing this definition."});
  const sheet = (id: unknown) => {budget.charge("maxCellReads", 1); return typeof id === "string" && queries.isProtected(id);};
  const table = (id: unknown) => {
    budget.charge("maxCellReads", 1);
    const owner = typeof id === "string" ? queries.tableSheetId(id) : undefined;
    return owner !== undefined && sheet(owner);
  };
  switch (command?.kind) {
    case "table.create":
    case "dataValidation.apply": case "dataValidation.create": case "dataValidation.update": case "dataValidation.remove": case "dataValidation.clearRanges":
    case "conditionalFormat.duplicate":
    case "conditionalFormat.create": case "conditionalFormat.update": case "conditionalFormat.remove":
    case "conditionalFormat.reorder": case "conditionalFormat.clearRanges":
      return sheet(command.sheetId) ? denied() : undefined;
    case "table.convertToRange":
    case "table.spliceRows": case "table.spliceColumns": case "table.setStyle": case "table.resizeColumns": case "table.resizeRows":
    case "table.setTotalsVisible": case "table.setColumnTotal": case "table.setColumnFormula": case "table.rename":
      return table(command.tableId) ? denied() : undefined;
    case "table.delete":
      if (Array.isArray(command.tableIds)) for (const id of command.tableIds) if (table(id)) return denied();
      return undefined;
    default: return undefined;
  }
}
