import type { SheetObject } from "./model/chart";

import { ownData, type Immutable } from "./internal/owned-data";
import type { PivotSource } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";
import { readDocumentRecord } from "./model/document-record";
import { decodeDocumentObjectHeaders } from "./features/document-object-headers";
import { decodeDocumentChart } from "./features/document-chart";
import { decodeDocumentImage } from "./features/document-image";
import { decodeDocumentSlicer } from "./features/document-slicer";

type Owners = Omit<Parameters<typeof decodeDocumentChart>[1], "sheetId" | "pivots"> & {
  readonly sources: Readonly<Record<string, Immutable<PivotSource>>>;
  readonly pivots: Readonly<Record<string, {readonly id: string; readonly sourceId: string}>>;
};

/** Root loading composition over already decoded owners. No feature receives
 * the workbook aggregate, a mutable kernel, or publication capabilities. */
export function decodeDocumentObjects(input: unknown, owners: Owners, budget: CalculationBudget) {
  const headers = decodeDocumentObjectHeaders(input, owners.sheets, budget);
  const sources: Record<string, {readonly fieldIds: readonly string[]}> = Object.create(null);
  // Resolve source fields only when a slicer needs them, without reading cells
  // or refreshing a retained Pivot result.
  function sourceFields(id: string) {
    if (Object.hasOwn(sources, id)) return;
    if (!Object.hasOwn(owners.sources, id)) throw new TypeError("Missing slicer source.");
    const source = owners.sources[id];
    if (source.kind === "range") {
      sources[id] = {fieldIds: source.fieldIds};
      return;
    }
    if (source.kind === "table" && !Object.hasOwn(owners.tables, source.tableId)) throw new TypeError("Missing slicer source table.");
    const fields = source.kind === "region" ? source.fields : owners.tables[source.tableId].columns;
    budget.charge("maxMaterializedCells", fields.length);
    sources[id] = {fieldIds: fields.map(field => field.id)};
  }
  const objects: Record<string, Immutable<SheetObject>> = Object.create(null);
  for (const [id, header] of Object.entries(headers)) {
    const descriptor = Object.getOwnPropertyDescriptor(input, id);
    if (!descriptor || !("value" in descriptor)) throw new TypeError("Invalid sheet-object entry.");
    const value = readDocumentRecord(descriptor.value, ["id", "kind", "name", "sheetId", "anchor", "zIndex", "chart", "image", "slicer"]);
    if (header.kind === "chart") {
      objects[id] = ownData({...header, kind: "chart", ...(value.chart === undefined ? {} : {
        chart: decodeDocumentChart(value.chart, {sheets: owners.sheets, tables: owners.tables, names: owners.names,
          pivots: owners.pivots, sheetId: header.sheetId}, budget),
      })});
    } else if (header.kind === "image") {
      objects[id] = ownData({...header, kind: "image", image: decodeDocumentImage(value.image, budget)});
    } else {
      const slicer = readDocumentRecord(value.slicer, ["sourceId", "fieldId", "pivotTableIds", "presentation", "selectedMemberKeys", "timelineLevel"]);
      if (typeof slicer.sourceId !== "string") throw new TypeError("Invalid slicer source.");
      sourceFields(slicer.sourceId);
      objects[id] = ownData({...header, kind: "slicer", slicer: decodeDocumentSlicer(slicer, sources, owners.pivots, budget)});
    }
  }
  return ownData(objects);
}
