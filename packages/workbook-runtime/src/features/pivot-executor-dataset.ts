import type {ResolvedPivotSource} from "@msheet/pivot";
import type {Immutable} from "../internal/owned-data";
import {restoreDomainData} from "../model/domain-data";
import type {StoredDomain} from "../model/value";

type Dataset = Pick<ResolvedPivotSource, "fields" | "records">;
const datasets = new WeakMap<object, WeakMap<object, Dataset>>();

/** Keys are runtime-owned immutable captures, never host-provided identity
 * claims. Only immutable-input executors receive these shared domain copies.
 * Error instances are also frozen; no mutable object reaches another task. */
export function readPivotExecutorDataset(source: Immutable<StoredDomain<Dataset>>): Dataset {
  let byFields = datasets.get(source.records);
  const previous = byFields?.get(source.fields);
  if (previous) return previous;
  const dataset = restoreDomainData<Dataset>({fields: source.fields, records: source.records});
  const pending: object[] = [dataset];
  while (pending.length) {
    const value = pending.pop()!;
    if (Object.isFrozen(value)) continue;
    for (const child of Object.values(value)) if (child && typeof child === "object") pending.push(child);
    Object.freeze(value);
  }
  if (!byFields) {byFields = new WeakMap(); datasets.set(source.records, byFields);}
  byFields.set(source.fields, dataset);
  return dataset;
}
