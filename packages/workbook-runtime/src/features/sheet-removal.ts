import type { AuthoredName as NamedRange } from "../model/workbook";
import { getNamedRangeScope } from "@msheet/core/named-ranges";
import { invalidateSheetRefsInFormula } from "@msheet/formula-language";
import type { CommandRejection } from "../command-rejection";
import { ownData, type Immutable } from "../internal/owned-data";

interface SheetIdentity { readonly id: string; readonly name: string; readonly visibility?: "visible" | "hidden" }
interface TableOwner { readonly id: string; readonly sheetId: string }
type PivotSourceOwner = { readonly id: string; readonly kind: "range" | "region"; readonly sheetId: string }
  | { readonly id: string; readonly kind: "table"; readonly tableId: string };
interface PivotOwner { readonly id: string; readonly sheetId: string; readonly sourceId: string }

/** Resolve cross-sheet deletion constraints before touching authored or derived
 * stores. The result is data; it grants no mutation or publication capability. */
export function prepareSheetRemoval(input: {
  readonly sheetId: string;
  readonly sheets: Readonly<Record<string, SheetIdentity>>;
  readonly order: readonly string[];
  readonly names: Readonly<Record<string, Immutable<NamedRange>>>;
  readonly tables: readonly TableOwner[];
  readonly pivotSources: readonly PivotSourceOwner[];
  readonly pivots: readonly PivotOwner[];
}): CommandRejection | {
  readonly status: "prepared";
  readonly sheetId: string;
  readonly sheetName: string;
  readonly order: readonly string[];
  readonly names: Readonly<Record<string, Immutable<NamedRange>>>;
  readonly removedTables: readonly string[];
  readonly removedPivotSources: readonly string[];
  readonly removedPivots: readonly string[];
} {
  const reject = (code: string, message: string): CommandRejection => ({status: "rejected", code, message});
  if (typeof input.sheetId !== "string" || !Object.hasOwn(input.sheets, input.sheetId)) return reject("missingSheet", "The worksheet does not exist.");
  const sheet = input.sheets[input.sheetId];
  const order = input.order.filter(id => id !== sheet.id);
  if (!order.length || !order.some(id => input.sheets[id].visibility !== "hidden")) return reject("lastVisibleSheet", "A workbook must retain a visible worksheet.");
  const removedTables = new Set(input.tables.filter(table => table.sheetId === sheet.id).map(table => table.id));
  const removedPivots = new Set(input.pivots.filter(pivot => pivot.sheetId === sheet.id).map(pivot => pivot.id));
  const removedPivotSources = new Set(input.pivotSources.filter(source => source.kind !== "table" ? source.sheetId === sheet.id : removedTables.has(source.tableId)).map(source => source.id));
  if (input.pivots.some(pivot => !removedPivots.has(pivot.id) && removedPivotSources.has(pivot.sourceId))) {
    return reject("pivotSourceInUse", "Another worksheet contains a PivotTable using this worksheet's source data.");
  }
  const names = Object.fromEntries(Object.entries(input.names).flatMap(([key, name]) => {
    const scope = getNamedRangeScope(name);
    if (scope.kind === "worksheet" && scope.sheetId === sheet.id) return [];
    if (name.source && !name.referenceError && removedPivots.has(name.source.pivotTableId)) return [];
    const refersTo = name.refersTo === undefined ? undefined : invalidateSheetRefsInFormula(name.refersTo, sheet.name, {decimalSeparator: "."});
    if (name.sheetId === sheet.id) {
      // General definitions use this ID as their authoring base; rectangular
      // names use it as the actual target, which must remain permanently broken.
      return [[key, name.refersTo === undefined ? ownData({...name, referenceError: "#REF!" as const})
        : ownData({...name, sheetId: order[0], refersTo})]];
    }
    return [[key, refersTo === name.refersTo ? name : ownData({...name, refersTo})]];
  }));
  return ownData({status: "prepared", sheetId: sheet.id, sheetName: sheet.name, order, names,
    removedTables: [...removedTables], removedPivotSources: [...removedPivotSources], removedPivots: [...removedPivots]});
}
