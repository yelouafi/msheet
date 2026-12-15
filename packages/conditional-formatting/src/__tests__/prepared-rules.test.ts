import {captureEvaluationClock} from "@msheet/core/temporal";
import {numberBackend} from "@msheet/core/numeric";
import {resolveValueConversion} from "@msheet/formula/coercion";
import { expect, it } from "vitest";
import type { ConditionalFormatRule, Worksheet } from "@msheet/core/types";
import { cellKey } from "@msheet/core/cell-address";
import { createConditionalFormatEvaluationCache, getConditionalFormatPatch, prepareConditionalFormatRules } from "../index";

function rule(): ConditionalFormatRule {
  return {id: "r", priority: 0, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
    condition: {type: "cellValue", operator: "greaterThan", value: 3}, format: {bgColor: "#ff0000"}};
}
function sheet(rules: ConditionalFormatRule[]): Worksheet {
  return {id: "s", name: "S", cells: {[cellKey(0, 0)]: {input: "5", value: {kind: "number", value: 5}}},
    borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {}, conditionalFormats: rules};
}
const coord = {row: 0, col: 0};

it("invalidates legacy normalization after nested edits and in-place rule replacement", () => {
  const input = rule(), source = sheet([input]);
  expect(getConditionalFormatPatch(source, coord, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toMatchObject({bgColor: "#ff0000"});
  input.condition = {type: "cellValue", operator: "greaterThan", value: 9};
  expect(getConditionalFormatPatch(source, coord, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBeUndefined();
  input.condition.value = 1; input.format.bgColor = "#00ff00";
  expect(getConditionalFormatPatch(source, coord, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toMatchObject({bgColor: "#00ff00"});
  input.ranges[0].start.row = 1;
  expect(getConditionalFormatPatch(source, coord, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBeUndefined();
  source.conditionalFormats![0] = rule();
  expect(getConditionalFormatPatch(source, coord, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toMatchObject({bgColor: "#ff0000"});
});

it("does not mistake a shallowly frozen legacy array for immutable rules", () => {
  const input = rule(), rules = [input], source = sheet(rules);
  Object.freeze(rules);
  expect(getConditionalFormatPatch(source, coord, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toMatchObject({bgColor: "#ff0000"});
  input.format.bgColor = "#0000ff";
  expect(getConditionalFormatPatch(source, coord, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toMatchObject({bgColor: "#0000ff"});
});

it("owns prepared rule sets without freezing caller data or observing later mutations", () => {
  const input = rule(), rules = [input], prepared = prepareConditionalFormatRules(rules);
  const source = {...sheet([]), conditionalFormats: prepared};
  input.condition = {type: "blank", operator: "blank"};
  input.format.bgColor = "#0000ff"; input.ranges[0].start.row = 2; rules.length = 0;
  expect(getConditionalFormatPatch(source, coord, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toMatchObject({bgColor: "#ff0000"});
  expect(Object.isFrozen(input)).toBe(false);
  for (const value of [prepared, prepared[0], prepared[0].condition, prepared[0].format, prepared[0].ranges, prepared[0].ranges[0].start])
    expect(Object.isFrozen(value)).toBe(true);
});

it("retains stable prepared rule identities for snapshot statistics reuse", () => {
  const input = rule(); input.condition = {type: "duplicateValues", operator: "duplicate"};
  const source = {...sheet([]), conditionalFormats: prepareConditionalFormatRules([input])};
  let reads = 0, reservations = 0;
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), cache: createConditionalFormatEvaluationCache(), getCellData: () => {
    reads++; return {input: "5", value: {kind: "number" as const, value: 5}};
  }, reserveStatistics: () => {reservations++;}};
  expect(getConditionalFormatPatch(source, coord, options)).toMatchObject({bgColor: "#ff0000"});
  const firstReads = reads;
  expect(getConditionalFormatPatch(source, {row: 1, col: 0}, options)).toMatchObject({bgColor: "#ff0000"});
  expect(reads - firstReads).toBeLessThan(firstReads);
  expect(reservations).toBe(1);
});
