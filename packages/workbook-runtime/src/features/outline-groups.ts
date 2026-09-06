import type { WorksheetOutlineGroup } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import { decodeDocumentOutline } from "./document-outline";
import type { CalculationBudget } from "../model/calculation-limits";

export function prepareOutlineGroups(current: readonly Immutable<WorksheetOutlineGroup>[], count: number, edit:
  | {readonly kind: "create"; readonly id: string; readonly start: number; readonly end: number; readonly collapsed: boolean}
  | {readonly kind: "collapse"; readonly id: string; readonly collapsed: boolean}
  | {readonly kind: "remove"; readonly ids: readonly string[]}, budget: CalculationBudget) {
  if (edit.kind === "create") {
    budget.charge("maxMaterializedCells", current.length + 1);
    return decodeDocumentOutline([...current, {id: edit.id, start: edit.start, end: edit.end, collapsed: edit.collapsed}], count, budget);
  }
  budget.charge("maxCellReads", current.length);
  if (edit.kind === "collapse") {
    if (typeof edit.id !== "string" || typeof edit.collapsed !== "boolean") throw new TypeError("Invalid outline collapse command.");
    const group = current.find(group => group.id === edit.id);
    if (!group) throw new TypeError("Outline group does not exist on this axis.");
    if (group.collapsed === edit.collapsed) return current;
    budget.charge("maxMaterializedCells", current.length);
    return ownData(current.map(group => group.id === edit.id ? {...group, collapsed: edit.collapsed} : group));
  }
  if (!Array.isArray(edit.ids) || edit.ids.some(id => typeof id !== "string" || !id)) throw new TypeError("Expected outline group IDs.");
  budget.charge("maxMaterializedCells", edit.ids.length + current.length);
  const ids = new Set(edit.ids), known = new Set(current.map(group => group.id));
  for (const id of ids) if (!known.has(id)) throw new TypeError("Outline group does not exist on this axis.");
  return ids.size ? ownData(current.filter(group => !ids.has(group.id))) : current;
}
