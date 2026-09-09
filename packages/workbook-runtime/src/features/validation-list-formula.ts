import type {DataValidationCondition} from "@msheet/core/types";
import {isValidNamedRangeName} from "@msheet/core/named-ranges";
import {serializeDefinedName} from "@msheet/formula-language";
import type {Immutable} from "../internal/owned-data";

/** Named list references can use the same historical reference programs as
 * formula conditions. Invalid/unresolved name text must never become executable
 * formula syntax merely because the rule was moved or structurally edited. */
export function validationListFormula(condition: Immutable<DataValidationCondition>) {
  if (condition.kind !== "list" || condition.source.kind !== "namedRange" || !isValidNamedRangeName(condition.source.name)) return undefined;
  return `=${serializeDefinedName(condition.source.name.trim())}`;
}
