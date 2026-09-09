import { decodeDocumentAreaReference } from "../features/document-area-reference";
import {decodeNameReferenceScope} from "../features/name-reference-scope";
import type { CalculationBudget } from "./calculation-limits";
import type { CellHyperlink } from "./cell";
import type { CellNote } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import { readDocumentRecord } from "./document-record";

export function decodeDocumentNote(input: unknown): Immutable<CellNote> {
  const note = readDocumentRecord(input, ["author", "text"]);
  if (typeof note.author !== "string" || typeof note.text !== "string") throw new TypeError("Invalid document note.");
  return ownData({author: note.author, text: note.text});
}

/** Links are durable data, not a request to navigate or perform network I/O.
 * Unresolved target names/sheets remain representable, like broken external
 * URLs; navigation resolves availability when invoked. Coordinates remain safe
 * logical addresses even when beyond a target's current allocated grid. */
export function decodeDocumentHyperlink(input: unknown, budget: CalculationBudget): Immutable<CellHyperlink> {
  const link = readDocumentRecord(input, ["kind", "target", "location", "sheetId", "range", "areas", "name", "scope", "tooltip", "display"]);
  const optional: {tooltip?: string; display?: string} = {};
  for (const key of ["tooltip", "display"] as const) {
    if (link[key] !== undefined) {
      if (typeof link[key] !== "string") throw new TypeError("Invalid document hyperlink metadata.");
      optional[key] = link[key];
    }
  }
  const only = (...fields: string[]) => Object.keys(link).every(key => ["kind", "tooltip", "display", ...fields].includes(key));
  if (link.kind === "external" && only("target", "location") && typeof link.target === "string" && link.target.length > 0) {
    if (link.location !== undefined && typeof link.location !== "string") throw new TypeError("Invalid document hyperlink location.");
    return ownData({kind: "external", target: link.target, ...optional,
      ...(link.location === undefined ? {} : {location: link.location})});
  }
  if (link.kind === "namedRange" && only("name", "scope") && typeof link.name === "string" && link.name.length > 0) {
    const scope = link.scope === undefined ? undefined : decodeNameReferenceScope(link.scope, undefined, budget);
    return ownData({kind: "namedRange", name: link.name, ...(scope ? {scope} : {}), ...optional});
  }
  if (link.kind === "range" && only("sheetId", "areas") && link.areas !== undefined) {
    const reference = decodeDocumentAreaReference({sheetId: link.sheetId, areas: link.areas}, budget);
    return ownData({kind: "range", ...reference, ...optional});
  }
  if (link.kind === "range" && only("sheetId", "range") && typeof link.sheetId === "string" && link.sheetId.length > 0) {
    const range = readDocumentRecord(link.range, ["start", "end"]);
    const coordinate = (input: unknown) => {
      const coord = readDocumentRecord(input, ["row", "col"]);
      if (![coord.row, coord.col].every(value => typeof value === "number" && Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER)) {
        throw new TypeError("Invalid document hyperlink coordinate.");
      }
      return {row: coord.row as number, col: coord.col as number};
    };
    // Preserve endpoint order; navigation/structural rules own its interpretation.
    return ownData({kind: "range", sheetId: link.sheetId, range: {start: coordinate(range.start), end: coordinate(range.end)}, ...optional});
  }
  throw new TypeError("Invalid document hyperlink variant.");
}
