import type { PivotMemberNode, PivotMemberReference, PivotResultValueRole } from "@msheet/core/pivot-definition";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import { decodeDocumentValue } from "../model/document-value";
import type { StoredDomain } from "../model/value";

type Node = Immutable<StoredDomain<PivotMemberNode>>;
/** Validate saved semantic cell coordinates against owned result hierarchies.
 * Aggregate correctness and complete cell coverage are later result checks. */
export function decodeDocumentPivotResultCells(input: unknown, rowTree: readonly Node[], columnTree: readonly Node[], measureIds: readonly string[], includedRecordCount: number, budget: CalculationBudget) {
  const index = (tree: readonly Node[]) => {
    const result = new Map<string, {node: Node; parent: string | null}>();
    const pending: {nodes: readonly Node[]; parent: string | null}[] = [{nodes: tree, parent: null}];
    while (pending.length) {
      const current = pending.pop()!;
      budget.charge("maxMaterializedCells", current.nodes.length);
      for (const node of current.nodes) {
        result.set(node.id, {node, parent: current.parent});
        if (node.children.length) pending.push({nodes: node.children, parent: node.id});
      }
    }
    return result;
  };
  const rows = index(rowTree), columns = index(columnTree), measures = new Set(measureIds);
  const list = (input: unknown) => {
    if (!Array.isArray(input)) throw new TypeError("Expected Pivot result list.");
    budget.charge("maxMaterializedCells", input.length);
    const result: unknown[] = [];
    for (let i = 0; i < input.length; i++) {
      const field = Object.getOwnPropertyDescriptor(input, String(i));
      if (!field || !("value" in field)) throw new TypeError("Invalid Pivot result list entry.");
      result.push(field.value);
    }
    return result;
  };
  const path = (input: unknown, nodes: ReturnType<typeof index>) => {
    let parent: string | null = null;
    return list(input).map(input => {
      budget.charge("maxDependencyEdges", 1);
      const value = record(input, ["fieldId", "memberId", "memberKey", "value", "displayValue"]);
      const entry = typeof value.memberId === "string" ? nodes.get(value.memberId) : undefined;
      if (!entry || entry.parent !== parent || entry.node.fieldId !== value.fieldId || entry.node.memberKey !== value.memberKey) throw new TypeError("Invalid Pivot result member path.");
      const memberValue = decodeDocumentValue(value.value), displayValue = decodeDocumentValue(value.displayValue);
      if (!equalData(memberValue, entry.node.value) || !equalData(displayValue, entry.node.displayValue)) throw new TypeError("Pivot member reference disagrees with its hierarchy.");
      parent = entry.node.id;
      return ownData({fieldId: entry.node.fieldId, memberId: entry.node.id, memberKey: entry.node.memberKey, value: memberValue, displayValue}) satisfies Immutable<StoredDomain<PivotMemberReference>>;
    });
  };
  const identities = new Set<string>();
  return ownData(list(input).map(input => {
    const value = record(input, ["value", "role", "coordinates", "sourceRecordCount", "nonBlankValueCount", "numericValueCount"]);
    if (typeof value.role !== "string" || !["value", "rowSubtotal", "columnSubtotal", "subtotal", "rowGrandTotal", "columnGrandTotal", "grandTotal"].includes(value.role)) throw new TypeError("Invalid Pivot result role.");
    const counts = [value.sourceRecordCount, value.nonBlankValueCount, value.numericValueCount];
    if (counts.some(count => typeof count !== "number" || !Number.isSafeInteger(count) || count < 0)
      || (counts[0] as number) > includedRecordCount || (counts[1] as number) > (counts[0] as number) || (counts[2] as number) > (counts[1] as number)) throw new TypeError("Invalid Pivot result counts.");
    const coordinates = record(value.coordinates, ["row", "column", "measureId"]);
    if (typeof coordinates.measureId !== "string" || !measures.has(coordinates.measureId)) throw new TypeError("Unknown Pivot result measure.");
    const row = path(coordinates.row, rows), column = path(coordinates.column, columns);
    const identity = JSON.stringify([value.role, coordinates.measureId, row.map(item => item.memberId), column.map(item => item.memberId)]);
    if (identities.has(identity)) throw new TypeError("Duplicate Pivot result cell.");
    identities.add(identity);
    return {value: decodeDocumentValue(value.value), role: value.role as PivotResultValueRole, coordinates: {row, column, measureId: coordinates.measureId},
      sourceRecordCount: counts[0] as number, nonBlankValueCount: counts[1] as number, numericValueCount: counts[2] as number};
  }));
}
