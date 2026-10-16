import type { CalculationDependencies, CalculationRangeRead } from "../model/calculation-dependencies";
import { ownData } from "../internal/owned-data";
import {NumericDependencyRanges} from "../internal/numeric-dependency-ranges";
import {emptyDependencyMetadata, type DependencyMetadata, type ReadKind} from "../internal/dependency-trace";
type Reads<T> = T | Map<string, T> | undefined;
type Visibility = CalculationDependencies["visibility"][number];
type Table = CalculationDependencies["tables"][number];
type FunctionRead = CalculationDependencies["functions"][number];
type Name = CalculationDependencies["names"][number];
const empty = ownData([]);
const visibilityEqual = (a: Visibility, b: Visibility) => a.sheet === b.sheet && a.row === b.row && a.kind === b.kind;
const tableEqual = (a: Table, b: Table) => a.name === b.name && a.sheetId === b.sheetId;
const functionEqual = (a: FunctionRead, b: FunctionRead) => a.id === b.id && a.volatile === b.volatile;
const functionKeyEqual = (a: FunctionRead, b: FunctionRead) => a.id === b.id;
const functionKey = (a: FunctionRead) => a.id;
const nameEqual = (a: Name, b: Name) => a.name === b.name && a.qualifier === b.qualifier && a.sheetId === b.sheetId;

/** The common single read needs neither a deduplication map nor a serialized
 * key. Promotion preserves insertion order and last-write function metadata. */
function add<T>(reads: Reads<T>, read: T, equal: (a: T, b: T) => boolean, key: (read: T) => string = JSON.stringify): Reads<T> {
  if (reads === undefined) return read;
  if (reads instanceof Map) { reads.set(key(read), read); return reads; }
  if (equal(reads, read)) return read;
  return new Map([[key(reads), reads], [key(read), read]]);
}

function finish<T>(reads: Reads<T>, previous: readonly T[] | undefined, equal: (a: T, b: T) => boolean): readonly T[] {
  if (reads === undefined) return previous?.length === 0 ? previous : empty;
  if (!(reads instanceof Map)) {
    if (previous?.length === 1 && equal(reads, previous[0])) return previous;
    return ownData([reads]) as readonly T[];
  }
  let index = 0, matches = previous?.length === reads.size;
  if (matches) for (const read of reads.values()) {
    if (!equal(read, previous![index++])) { matches = false; break; }
  }
  if (matches) return previous!;
  // Reuse owned entries when just one observation changes. Fresh records are
  // captured here so subsequent collector writes cannot alter a finished trace.
  index = 0;
  return ownData([...reads.values()].map(read => {
    const retained = previous?.[index++];
    return retained && equal(read, retained) ? retained : read;
  })) as readonly T[];
}

/** One evaluation's read collector, with no state or publication authority. */
export class CalculationReads {
  #visibility: Reads<Visibility>;
  #tables: Reads<Table>;
  #functions: Reads<FunctionRead>;
  #occupancy?: NumericDependencyRanges;
  #values?: NumericDependencyRanges;
  #inputs?: NumericDependencyRanges;
  #names: Reads<Name>;
  visibility(sheet: string, row: number, kind: "filtered" | "hidden"): void {
    this.#visibility = add(this.#visibility, {sheet: sheet.toUpperCase(), row, kind}, visibilityEqual);
  }

  range(kind: "values" | "inputs" | "occupancy", range: CalculationRangeRead): void {
    this.rangeFields(kind, range.sheet, range.top, range.left, range.bottom, range.right);
  }
  rangeFields(kind: ReadKind, sheet: string, top: number, left: number, bottom: number, right: number): void {
    const reads = kind === "values" ? this.#values ??= new NumericDependencyRanges()
      : kind === "inputs" ? this.#inputs ??= new NumericDependencyRanges() : this.#occupancy ??= new NumericDependencyRanges();
    reads.add(sheet, top, left, bottom, right);
  }
  numericRanges(kind: ReadKind): NumericDependencyRanges | undefined {
    return kind === "values" ? this.#values : kind === "inputs" ? this.#inputs : this.#occupancy;
  }
  finishMetadata(previous?: DependencyMetadata): DependencyMetadata {
    if (!this.#visibility && !this.#tables && !this.#functions && !this.#names) return emptyDependencyMetadata;
    const visibility = finish(this.#visibility, previous?.visibility, visibilityEqual);
    const tables = finish(this.#tables, previous?.tables, tableEqual);
    const functions = finish(this.#functions, previous?.functions, functionEqual);
    const names = finish(this.#names, previous?.names, nameEqual);
    if (previous && visibility === previous.visibility && tables === previous.tables && functions === previous.functions && names === previous.names) return previous;
    return ownData({visibility, tables, functions, names});
  }
  name(name: string, qualifier: string | undefined, sheetId: string): void {
    this.#names = add(this.#names, {name: name.trim().toUpperCase(), qualifier: qualifier?.toUpperCase() ?? null, sheetId}, nameEqual);
  }
  table(name: string | undefined, sheetId: string): void {
    this.#tables = add(this.#tables, {name: name?.toUpperCase() ?? null, sheetId}, tableEqual);
  }
  function(id: string, volatile: boolean): void { this.#functions = add(this.#functions, {id, volatile}, functionKeyEqual, functionKey); }
  /** Also depend on everything `other` read. */
  merge(other: CalculationReads): void {
    const reads = other.finish();
    for (const read of reads.visibility) this.visibility(read.sheet, read.row, read.kind);
    for (const read of reads.tables) this.table(read.name ?? undefined, read.sheetId);
    for (const read of reads.functions) this.function(read.id, read.volatile);
    for (const read of reads.occupancy) this.range("occupancy", read);
    for (const read of reads.values) this.range("values", read);
    for (const read of reads.inputs) this.range("inputs", read);
    for (const read of reads.names) this.name(read.name, read.qualifier ?? undefined, read.sheetId);
  }
  finish(previous?: CalculationDependencies): CalculationDependencies {
    const retained = previous && ownData(previous);
    const visibility = finish(this.#visibility, retained?.visibility, visibilityEqual);
    const tables = finish(this.#tables, retained?.tables, tableEqual);
    const functions = finish(this.#functions, retained?.functions, functionEqual);
    const occupancy = this.#occupancy?.finish(retained?.occupancy) ?? (retained?.occupancy.length === 0 ? retained.occupancy : empty);
    const values = this.#values?.finish(retained?.values) ?? (retained?.values.length === 0 ? retained.values : empty);
    const inputs = this.#inputs?.finish(retained?.inputs) ?? (retained?.inputs.length === 0 ? retained.inputs : empty);
    const names = finish(this.#names, retained?.names, nameEqual);
    if (retained && visibility === retained.visibility && tables === retained.tables && functions === retained.functions
      && occupancy === retained.occupancy && values === retained.values && inputs === retained.inputs && names === retained.names) return retained;
    return ownData({visibility, tables, functions, occupancy, values, inputs, names});
  }
}
