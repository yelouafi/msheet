import {pivotNameKey} from "@msheet/core";
import { isValidSpreadsheetTableName } from "@msheet/core/tables";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { isValidWorksheetName } from "../model/sheet-name";

export interface SheetCopyNamedOwner { readonly id: string; readonly name: string; readonly sheetId?: string }
type NameKind = "sheets" | "tables" | "pivots" | "objects";
export type SheetCopyNameCatalog = Readonly<Record<NameKind, readonly SheetCopyNamedOwner[]>>;

/** Root supplies all existing owners and defined names, including names outside
 * the copied sheet. Reserve every source name before generating any destination
 * so subsequent formula rewrites cannot accidentally rename a second source. */
export function prepareSheetCopyNames(copied: SheetCopyNameCatalog, occupied: SheetCopyNameCatalog,
  definedNames: readonly string[], budget: CalculationBudget, reservedSheetNames: readonly string[] = []): Immutable<Record<NameKind, Record<string, string>>> {
  const result = Object.create(null) as Record<NameKind, Record<string, string>>;
  for (const kind of ["sheets", "tables", "pivots", "objects"] as const) {
    const normalize = (name: string) => kind === "sheets" ? name.toUpperCase() : kind === "pivots" ? pivotNameKey(name) : name.trim().toUpperCase();
    const valid = (name: string) => kind === "sheets" ? isValidWorksheetName(name)
      : kind === "tables" ? isValidSpreadsheetTableName(name) : !!name.trim();
    const names = new Set<string>();
    const pivotNamesBySheet = new Map<string, Set<string>>();
    const owners = new Map<string, string>();
    for (const owner of occupied[kind]) {
      budget.charge("maxExpressionSteps", 1 + owner.id.length + owner.name.length);
      const scopeNames = kind === "pivots" ? pivotNamesBySheet.get(owner.sheetId ?? "") ?? new Set<string>() : names;
      if (!owner.id || !valid(owner.name) || owners.has(owner.id) || kind === "pivots" && !owner.sheetId
        || kind !== "objects" && scopeNames.has(normalize(owner.name)))
        throw new TypeError("Invalid occupied sheet copy name owner.");
      budget.charge("maxMaterializedCells", 2);
      owners.set(owner.id, owner.name);
      scopeNames.add(normalize(owner.name));
      if (kind === "pivots") pivotNamesBySheet.set(owner.sheetId!, scopeNames);
    }
    for (const name of kind === "tables" ? definedNames : kind === "sheets" ? reservedSheetNames : []) {
      budget.charge("maxExpressionSteps", 1 + name.length);
      budget.charge("maxMaterializedCells", 1);
      names.add(normalize(name));
    }
    const mapping: Record<string, string> = Object.create(null);
    result[kind] = mapping;
    for (const owner of copied[kind]) {
      budget.charge("maxExpressionSteps", 1 + owner.id.length + owner.name.length);
      if (owners.get(owner.id) !== owner.name || Object.hasOwn(mapping, owner.id))
        throw new TypeError("Invalid copied sheet name owner.");
      if (kind === "pivots") {
        // Believed to match Excel (unverified): copying a sheet keeps its PivotTable names.
        budget.charge("maxMaterializedCells", 1);
        mapping[owner.id] = owner.name;
        continue;
      }
      const base = kind === "sheets" ? owner.name : owner.name.trim();
      for (let ordinal = 2; ; ordinal++) {
        const suffix = kind === "sheets" || kind === "objects" ? ` (${ordinal})` : `_${ordinal}`;
        const maximum = kind === "sheets" ? 31 : kind === "tables" ? 255 : base.length + suffix.length;
        // Avoid cutting a surrogate pair when a long worksheet title is clipped.
        let stem = base.slice(0, maximum - suffix.length);
        if (/[\uD800-\uDBFF]$/.test(stem)) stem = stem.slice(0, -1);
        const candidate = stem + suffix;
        budget.charge("maxExpressionSteps", 1 + candidate.length);
        if (!valid(candidate)) throw new TypeError("Invalid generated sheet copy name.");
        if (names.has(normalize(candidate))) continue;
        budget.charge("maxMaterializedCells", 2);
        names.add(normalize(candidate));
        mapping[owner.id] = candidate;
        break;
      }
    }
  }
  return ownData(result);
}
