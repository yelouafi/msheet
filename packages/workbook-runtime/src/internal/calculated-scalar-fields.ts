import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import type {CellValue} from "@msheet/core/types";
import type {DocumentValueFields} from "../model/document-value";
import type {CellFieldReader} from "./cell-field";

const root = Object.freeze([] as string[]), value = Object.freeze(["value"]), kind = Object.freeze(["value", "kind"]),
  numeric = Object.freeze(["value", "value"]), type = Object.freeze(["value", "type"]), message = Object.freeze(["value", "message"]);
const errors = new Set<string>(Object.values(ErrorType));

/** Prove the complete scalar record shape. Undefined fields, arrays, spills and
 * all other graphs must use the complete logical comparison/read instead. */
export function calculatedScalarFields(read: CellFieldReader): DocumentValueFields | undefined {
  if (!read.hasOnly(root, ["value"], true)) return undefined;
  const scalar = read(value);
  if (scalar === null || typeof scalar === "boolean" || typeof scalar === "string") return ["scalar", scalar];
  const tag = read(kind);
  if (tag === "number" && read.hasOnly(value, ["kind", "value"], true)) {
    const number = read(numeric);
    if (typeof number === "number" && Number.isFinite(number)) return ["number", number];
  }
  if (tag === "error") {
    const error = read(type), text = read(message);
    if (typeof error === "string" && errors.has(error)
      && (text === undefined ? read.hasOnly(value, ["kind", "type"], true)
        : typeof text === "string" && read.hasOnly(value, ["kind", "type", "message"], true)))
      return ["error", error as ErrorType, text as string | undefined];
  }
  return undefined;
}

export function scalarDomainValue(fields: DocumentValueFields): CellValue {
  if (fields[0] === "scalar") return fields[1];
  return fields[0] === "number" ? {kind: "number", value: fields[1]} : new SpreadsheetError(fields[1], fields[2]);
}

export function equalScalarFields(before: DocumentValueFields, after: DocumentValueFields): boolean {
  return before.length === after.length && before.every((field, index) => Object.is(field, after[index]));
}
