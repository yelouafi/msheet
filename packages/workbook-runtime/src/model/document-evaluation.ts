import { ownData } from "../internal/owned-data";
import { readDocumentRecord } from "./document-record";

/** Retained calculation inputs must be valid without consulting the host clock
 * or consuming fresh randomness. Rebuilding indexes must retain this stamp. */
export function decodeDocumentEvaluation(input: unknown) {
  const value = readDocumentRecord(input, ["time", "randomSeed", "calculationSemantics"]);
  if (typeof value.time !== "number" || !Number.isFinite(value.time) || Math.abs(value.time) > 8640000000000000
    || !Number.isInteger(value.time) || typeof value.randomSeed !== "number" || !Number.isSafeInteger(value.randomSeed)
    || value.randomSeed < 0 || value.randomSeed > 4294967295) throw new TypeError("Invalid document evaluation inputs.");
  const semantics = value.calculationSemantics;
  if (semantics !== undefined && (typeof semantics !== "number" || !Number.isSafeInteger(semantics) || semantics < 0))
    throw new TypeError("Invalid document calculation semantics stamp.");
  return ownData({time: value.time, randomSeed: value.randomSeed, ...(semantics === undefined ? {} : {calculationSemantics: semantics})});
}
