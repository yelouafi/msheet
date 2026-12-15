import {captureEvaluationClock} from "@msheet/core/temporal";
import {numberBackend} from "@msheet/core/numeric";
import {resolveValueConversion} from "@msheet/formula/coercion";
import { expect, it, vi } from "vitest";
import type { Worksheet } from "@msheet/core/types";
import { createFormulaFunctionRegistry } from "@msheet/formula/function-registry";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { getConditionalFormatPatch, normalizeConditionalFormatRule } from "../index";

const registry = createFormulaFunctionRegistry(FORMULA_FUNCTION_PACKS);
function sheet(formula: string): Worksheet {
  const rule = normalizeConditionalFormatRule({id: "rule", ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
    condition: {type: "formula", formula}, format: {bold: true}}, 0, {functionRegistry: registry});
  if (!rule) throw new Error("Invalid test rule");
  return {id: "s", name: "Sheet1", cells: {}, borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {}, conditionalFormats: [rule]};
}

it.each(["=RAND()>0.5", "=RANDBETWEEN(0,9)>4", "=SUM(RANDARRAY(1,2))>1"])(
  "lets a host replay %s independently of read order", formula => {
    const source = sheet(formula);
    const createRandomSource = vi.fn(({cell}: {cell: {readonly row: number}}) => () => cell.row === 1 ? 0.9 : 0.1);
    const ambient = vi.spyOn(Math, "random").mockImplementation(() => {throw new Error("Ambient entropy accessed");});
    try {
      for (const row of [1, 0, 2, 1, 2, 0]) {
        expect(getConditionalFormatPatch(source, {row, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), functionRegistry: registry, createRandomSource}))
          .toEqual(row === 1 ? {bold: true} : undefined);
      }
      expect(createRandomSource).toHaveBeenCalledTimes(6);
      expect(createRandomSource.mock.calls[0][0]).toEqual({sheetId: "s", cell: {row: 1, col: 0}, ruleId: "rule", expression: formula.slice(1)});
      expect(ambient).not.toHaveBeenCalled();
    } finally {ambient.mockRestore();}
  },
);

it("surfaces host entropy failure instead of silently treating the rule as false", () => {
  const source = sheet("=RAND()>0.5"), failure = new Error("Entropy unavailable");
  expect(() => getConditionalFormatPatch(source, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), functionRegistry: registry,
    createRandomSource: () => () => {throw failure;}})).toThrow(failure);
  expect(getConditionalFormatPatch(source, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), functionRegistry: registry,
    createRandomSource: () => () => 0.9})).toEqual({bold: true});
});
