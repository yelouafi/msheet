import type {AuthoredCell, CalculatedCell} from "../model/workbook";
import {readStoredCellFields, storedCellCoordinatesInRange, type CellStore} from "./cell-store";

/** Root-only proof of document preparation, never inferred from empty programs. */
export interface DocumentFormulaFeed {readonly kind: "document-formula-feed"}
type Sheets = Readonly<Record<string, {readonly cells: CellStore<AuthoredCell>}>>;
interface Sources {readonly sheets: Sheets; readonly literals: Readonly<Record<string, CellStore<CalculatedCell>>>;
  readonly coordinates: Readonly<Record<string, CellStore<true>>>}
const feeds = new WeakMap<DocumentFormulaFeed, Sources>();

/** Called only by document preparation after classification and literal sealing. */
export function createDocumentFormulaFeed(sheets: Sheets, literals: Sources["literals"], coordinates: Sources["coordinates"]): DocumentFormulaFeed {
  const feed = Object.freeze({kind: "document-formula-feed" as const});
  feeds.set(feed, {sheets, literals, coordinates}); return feed;
}
export function releaseDocumentFormulaFeed(feed: DocumentFormulaFeed): void {feeds.delete(feed);}
export function documentFormulaSources(feed: DocumentFormulaFeed, sheets: Sheets, literals: Sources["literals"]) {
  const source = feeds.get(feed);
  if (!source || source.sheets !== sheets || source.literals !== literals)
    throw TypeError("Document formula feed does not match its sealed sources.");
  return source.coordinates;
}
export function* documentFormulas(authored: CellStore<AuthoredCell>, coordinates: CellStore<true>) {
  for (const [row, col] of storedCellCoordinatesInRange(coordinates, 0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)) {
    const read = readStoredCellFields(authored, row, col);
    if (read?.(["content", "kind"]) !== "formula") throw Error("Missing captured authored formula.");
    yield {row, col, source: read(["content", "formula"]) as string};
  }
}
