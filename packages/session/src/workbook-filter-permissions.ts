import type {CellRange} from "@msheet/core/types";
import type {WorkbookSessionSnapshot} from "./workbook-session";

/** Compute once per filter body, independently of the number of header columns.
 * Commands always recheck the current policy after queued edits. */
export function getWorkbookFilterPermissions(snapshot: WorkbookSessionSnapshot, sheetId: string, body: CellRange | null) {
  const protection = snapshot.workbook.sheet(sheetId).protection;
  const filterEnabled = !snapshot.editing && (!protection || protection.permissions.autoFilter);
  const sortProtection = body ? snapshot.workbook.sortProtection(sheetId, body) : "empty";
  const sortEnabled = !snapshot.editing && sortProtection === "allowed";
  return {enabled: filterEnabled || sortEnabled, filterEnabled, sortEnabled, sortProtection};
}
