import type { PivotMemberNode } from "@msheet/core/pivot-definition";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import { decodeDocumentValue } from "../model/document-value";
import type { StoredDomain } from "../model/value";

type Node = Immutable<StoredDomain<PivotMemberNode>>;
/** Iterative postorder decoding bounds nested input by the effective axis schema.
 * Member IDs/keys are preserved; their derivation is checked against effective
 * field metadata when the full result is assembled. */
export function decodeDocumentPivotTree(input: unknown, axisFieldIds: readonly string[], sourceRecordCount: number, budget: CalculationBudget) {
  if (!Number.isSafeInteger(sourceRecordCount) || sourceRecordCount < 0) throw new TypeError("Invalid Pivot source record count.");
  const ids = new Set<string>();
  interface Frame {input: unknown[]; index: number; depth: number; maxCount: number; count: number; nodes: Node[]; owner?: Omit<StoredDomain<PivotMemberNode>, "children">}
  const frame = (input: unknown, depth: number, maxCount: number, owner?: Frame["owner"]): Frame => {
    if (!Array.isArray(input) || input.length && depth >= axisFieldIds.length) throw new TypeError("Pivot member tree exceeds its axis schema.");
    budget.charge("maxMaterializedCells", input.length);
    return {input, depth, maxCount, owner, index: 0, count: 0, nodes: []};
  };
  const stack = [frame(input, 0, sourceRecordCount)];
  while (stack.length) {
    const current = stack[stack.length - 1];
    if (current.index === current.input.length) {
      const children = ownData(current.nodes);
      stack.pop();
      if (!stack.length) return children;
      stack[stack.length - 1].nodes.push(ownData({...current.owner!, children}));
      continue;
    }
    const field = Object.getOwnPropertyDescriptor(current.input, String(current.index++));
    if (!field || !("value" in field)) throw new TypeError("Invalid Pivot member entry.");
    budget.charge("maxDependencyEdges", 1);
    const value = record(field.value, ["id", "fieldId", "memberKey", "value", "displayValue", "recordCount", "children"]);
    if (typeof value.id !== "string" || !value.id.length || ids.has(value.id) || value.fieldId !== axisFieldIds[current.depth]
      || typeof value.memberKey !== "string" || !value.memberKey.length || typeof value.recordCount !== "number"
      || !Number.isSafeInteger(value.recordCount) || value.recordCount < 0 || value.recordCount > current.maxCount - current.count) throw new TypeError("Invalid Pivot member identity, axis or count.");
    ids.add(value.id); current.count += value.recordCount;
    const owner = {id: value.id, fieldId: value.fieldId, memberKey: value.memberKey, recordCount: value.recordCount,
      value: decodeDocumentValue(value.value), displayValue: decodeDocumentValue(value.displayValue)};
    stack.push(frame(value.children, current.depth + 1, value.recordCount, owner));
  }
  throw new TypeError("Invalid Pivot member tree.");
}
