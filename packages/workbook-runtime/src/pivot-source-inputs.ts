import type {PivotSourceInputs} from "./features/pivot-source-changes";
import type {Immutable} from "./internal/owned-data";
import type {WorkbookState} from "./model/workbook";

/** Root adapter for source change detection, without resolving source records. */
export function readPivotSourceInputs(state: Immutable<WorkbookState>, id: string): PivotSourceInputs {
  const source = state.document.pivotSources[id];
  const table = source.kind === "table" ? state.document.tables[source.tableId] : undefined;
  const sheetId = source.kind !== "table" ? source.sheetId : table?.sheetId;
  return {source, table, sheet: sheetId === undefined ? undefined : state.document.sheets[sheetId],
    calculated: sheetId === undefined ? null : state.calculation.cells[sheetId] ?? null,
    generated: sheetId === undefined ? undefined : state.calculation.generated[sheetId]};
}
