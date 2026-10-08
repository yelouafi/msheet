import type { CalculationBudget } from "./calculation-limits";

/** Validate untrusted cached data against independently reconstructed owned data.
 * Iterative comparison rejects unknown fields/accessors and permits JSON omission
 * only for undefined record properties. No input references are retained. */
export function validateDocumentDerivedData(input: unknown, expected: unknown, budget: CalculationBudget): void {
  const pending: {input: unknown; expected: unknown}[] = [{input, expected}];
  while (pending.length) {
    budget.charge("maxCellReads", 1);
    const pair = pending.pop()!;
    if (pair.expected === null || typeof pair.expected !== "object") {
      if (!Object.is(pair.input, pair.expected) && !(pair.input === 0 && pair.expected === 0)) throw new TypeError("Saved derived data disagrees with reconstructed output.");
      continue;
    }
    const array = Array.isArray(pair.expected);
    if (!pair.input || typeof pair.input !== "object" || Array.isArray(pair.input) !== array
      || ![null, Object.prototype, ...(array ? [Array.prototype] : [])].includes(Object.getPrototypeOf(pair.input))) throw new TypeError("Invalid saved derived data.");
    if (array && (pair.input as unknown[]).length !== (pair.expected as unknown[]).length) throw new TypeError("Saved derived data has a different array length.");
    const fields = Object.getOwnPropertyDescriptors(pair.input), keys = Reflect.ownKeys(fields);
    budget.charge("maxMaterializedCells", keys.length);
    const expectedRecord = pair.expected as Record<string, unknown>;
    for (const key of keys) {
      if (array && key === "length") continue;
      if (typeof key !== "string" || !("value" in fields[key]) || !Object.hasOwn(expectedRecord, key)) throw new TypeError("Invalid saved derived data field.");
      pending.push({input: fields[key].value, expected: expectedRecord[key]});
    }
    for (const key of Object.keys(expectedRecord)) {
      if (!Object.hasOwn(fields, key) && (array || expectedRecord[key] !== undefined)) throw new TypeError("Saved derived data is missing a field.");
    }
  }
}
