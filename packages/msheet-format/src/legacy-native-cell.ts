import {ownData} from "@msheet/core/owned-data";
import {ErrorType} from "@msheet/core/errors";
import type {CellData} from "@msheet/core/types";
import type {WorkbookDocumentCell, WorkbookDocumentResultCell} from "@msheet/workbook-runtime";
import {NativeWorkbookFormatError} from "./native-envelope";

type Authored = WorkbookDocumentCell["data"];
type Result = WorkbookDocumentResultCell["data"];
const errorTypes = new Set<string>(Object.values(ErrorType));

/** Private migration stage for parsed JSON cells. Cached formula/spill values
 * remain explicitly unverified until whole-document calculation reconstruction. */
export function mapLegacyNativeCell(input: unknown): {readonly authored: Authored; readonly cached: Result} {
  const cell = ownData(input);
  const fail = (): never => {throw new NativeWorkbookFormatError("invalid-document", "Invalid legacy native cell.");};
  if (!cell || typeof cell !== "object" || Array.isArray(cell)) return fail();
  const record = cell as Record<string, unknown>;
  if (Object.keys(record).some(key => !["input", "value", "source", "format", "spill", "hyperlink", "note", "commentThread"].includes(key))
    || typeof record.input !== "string" || !Object.hasOwn(record, "value")) return fail();
  const value = record.value;
  let stored: Result["value"];
  if (value === null || typeof value === "string" || typeof value === "boolean") stored = value;
  else if (value && typeof value === "object" && !Array.isArray(value)) {
    const fields = value as Record<string, unknown>;
    if (fields.kind === "number" && Object.keys(fields).every(key => key === "kind" || key === "value")
      && typeof fields.value === "number" && Number.isFinite(fields.value)) stored = {kind: "number", value: Object.is(fields.value, -0) ? 0 : fields.value};
    else if (typeof fields.type === "string" && errorTypes.has(fields.type) && Object.keys(fields).every(key => key === "type" || key === "message")
      && (fields.message === undefined || typeof fields.message === "string")) stored = {kind: "error", type: fields.type as ErrorType, ...(fields.message === undefined ? {} : {message: fields.message})};
    else return fail();
  } else return fail();
  // Detailed metadata/source/spill validation belongs to the complete runtime
  // document decoder. This stage only changes the legacy ownership encoding.
  const source = record.source as CellData["source"], spill = record.spill as CellData["spill"];
  if (source !== undefined && (!source || typeof source !== "object" || Array.isArray(source))) return fail();
  if (spill !== undefined && (!spill || typeof spill !== "object" || Array.isArray(spill))) return fail();
  let content: Authored["content"];
  if (spill?.kind === "child") {
    if (record.input !== "") return fail();
    content = {kind: "literal", input: "", value: null};
  }
  else if (source?.kind === "formula" || source === undefined && record.input.startsWith("=")) content = {kind: "formula", formula: record.input};
  else content = {kind: "literal", input: record.input, value: stored, ...(source === undefined ? {} : {source: source as Exclude<CellData["source"], {kind: "formula"}>})};
  const metadata = Object.fromEntries(["format", "hyperlink", "note", "commentThread"].filter(key => Object.hasOwn(record, key)).map(key => [key, record[key]]));
  return ownData({authored: {...metadata, content} as Authored, cached: {value: stored, ...(spill === undefined ? {} : {spill})}});
}
