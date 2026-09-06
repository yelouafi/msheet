import { ownData } from "@msheet/core/owned-data";
import { isCoordInBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableVisibleBounds, normalizeSpreadsheetTableStyleOptions } from "@msheet/core/tables";
import type { WorkbookSessionSnapshot } from "./workbook-session";

/** Active table follows the visible table body/header, independently of the
 * shape of the selected range. Commands capture the table's durable identity. */
export function getWorkbookToolbarTableReadModel(snapshot: WorkbookSessionSnapshot) {
  const activeTable = snapshot.editing ? null : Object.values(snapshot.workbook.tables).find(table => {
    if (table.sheetId !== snapshot.activeSheetId) return false;
    const bounds = getSpreadsheetTableVisibleBounds(table);
    return !!bounds && isCoordInBounds(bounds, snapshot.selection.activeCell);
  }) ?? null;
  if (!activeTable) return ownData({activeTable: null, enabled: false, convertToRangeCommand: null, styleOptions: null});
  const tableId = activeTable.id, style = normalizeSpreadsheetTableStyleOptions(undefined, activeTable.style);
  const enabled = !snapshot.workbook.sheet(activeTable.sheetId).protection;
  const option = (id: string, key: keyof typeof style, available = true) => ({id, checked: style[key], enabled: enabled && available,
    command: {kind: "table.setStyle" as const, tableId, options: {[key]: !style[key]}}});
  const options = [
    option("headerRow", "showHeaderRow", activeTable.hasHeaders),
    {id: "totalRow", checked: !!activeTable.showTotals, enabled,
      command: {kind: "table.setTotalsVisible" as const, tableId, visible: !activeTable.showTotals}},
    option("bandedRows", "bandedRows"), option("bandedColumns", "bandedColumns"),
    option("firstColumn", "firstColumn"), option("lastColumn", "lastColumn"),
    option("filterButton", "showFilterButtons", activeTable.hasHeaders && style.showHeaderRow),
  ];
  return ownData({activeTable, enabled, convertToRangeCommand: {kind: "table.delete" as const, tableIds: [tableId]}, styleOptions: {options}});
}
