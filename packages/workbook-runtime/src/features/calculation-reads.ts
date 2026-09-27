import type { CalculationDependencies, CalculationRangeRead } from "../model/calculation-dependencies";
import { ownData } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";

/** One evaluation's read collector, with no state or publication authority. */
export class CalculationReads {
  readonly #visibility = new Map<string, CalculationDependencies["visibility"][number]>();
  visibility(sheet: string, row: number, kind: "filtered" | "hidden"): void {
    const read = ownData({sheet: sheet.toUpperCase(), row, kind});
    this.#visibility.set(JSON.stringify(read), read);
  }
  readonly #tables = new Map<string, CalculationDependencies["tables"][number]>();
  readonly #functions = new Map<string, { readonly id: string; readonly volatile: boolean }>();
  readonly #occupancy = new Map<string, CalculationRangeRead>();
  readonly #values = new Map<string, CalculationRangeRead>();
  readonly #inputs = new Map<string, CalculationRangeRead>();
  readonly #names = new Map<string, CalculationDependencies["names"][number]>();

  range(kind: "values" | "inputs" | "occupancy", range: CalculationRangeRead): void {
    const owned = ownData({ ...range, sheet: range.sheet.toUpperCase() });
    (kind === "values" ? this.#values : kind === "inputs" ? this.#inputs : this.#occupancy).set(JSON.stringify(owned), owned);
  }
  name(name: string, qualifier: string | undefined, sheetId: string): void {
    const owned = ownData({ name: name.trim().toUpperCase(), qualifier: qualifier?.toUpperCase() ?? null, sheetId });
    this.#names.set(JSON.stringify(owned), owned);
  }
  table(name: string | undefined, sheetId: string): void {
    const read = ownData({name: name?.toUpperCase() ?? null, sheetId});
    this.#tables.set(JSON.stringify(read), read);
  }
  function(id: string, volatile: boolean): void { this.#functions.set(id, ownData({ id, volatile })); }
  finish(previous?: CalculationDependencies): CalculationDependencies {
    const reads = { visibility: [...this.#visibility.values()], tables: [...this.#tables.values()], occupancy: [...this.#occupancy.values()], functions: [...this.#functions.values()], values: [...this.#values.values()], inputs: [...this.#inputs.values()], names: [...this.#names.values()] };
    const retained = previous && ownData(previous);
    return retained && equalData(retained, reads) ? retained : ownData(reads);
  }
}
