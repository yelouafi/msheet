import { ownData } from "../internal/owned-data";
import { readDocumentRecord } from "./document-record";

function decodeEvaluationInputs(value: Readonly<Record<string, unknown>>) {
  if (typeof value.time !== "number" || !Number.isFinite(value.time) || Math.abs(value.time) > 8640000000000000
    || !Number.isInteger(value.time) || typeof value.randomSeed !== "number" || !Number.isSafeInteger(value.randomSeed)
    || typeof value.timeZoneOffsetMinutes !== "number" || !Number.isInteger(value.timeZoneOffsetMinutes)
    || Math.abs(value.timeZoneOffsetMinutes) > 1080 || value.randomSeed < 0 || value.randomSeed > 4294967295) throw new TypeError("Invalid document evaluation inputs.");
  return {time: value.time, timeZoneOffsetMinutes: value.timeZoneOffsetMinutes, randomSeed: value.randomSeed};
}

/** A formula retains only its captured clock and seed, never workbook semantics. */
export function decodeFormulaEvaluationInput(input: unknown) {
  let value: Readonly<Record<string, unknown>>;
  try {value = readDocumentRecord(input, ["time", "timeZoneOffsetMinutes", "randomSeed"]);}
  catch {throw new TypeError("Invalid document evaluation inputs.");}
  return ownData(decodeEvaluationInputs(value));
}

/** Retained calculation inputs must be valid without consulting the host clock
 * or consuming fresh randomness. Rebuilding indexes must retain this stamp. */
export function decodeImportEvaluation(input: unknown) {
  const value = readDocumentRecord(input, ["time", "timeZoneOffsetMinutes", "randomSeed", "calculationSemantics"]);
  const evaluation = decodeEvaluationInputs(value);
  const semantics = value.calculationSemantics;
  if (semantics !== undefined && (typeof semantics !== "number" || !Number.isSafeInteger(semantics) || semantics < 0))
    throw new TypeError("Invalid document calculation semantics stamp.");
  return ownData({...evaluation, ...(semantics === undefined ? {} : {calculationSemantics: semantics})});
}

/** Native documents require the engine stamp; fresh imports need only clock and seed. */
export function decodeDocumentEvaluation(input: unknown) {
  const evaluation = decodeImportEvaluation(input);
  if (evaluation.calculationSemantics === undefined) throw new TypeError("Invalid document calculation semantics stamp.");
  return ownData({...evaluation, calculationSemantics: evaluation.calculationSemantics});
}
