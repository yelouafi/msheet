import {it} from "vitest";
import {createFormulaPackAuditRunner} from "@msheet/formula/test-utils/conformity";
import {FORMULA_FUNCTION_PACK as TEXT_PACK} from "@msheet/formula-pack-text";
import {FORMULA_FUNCTION_PACK} from "../../index";

const runAuditCase = createFormulaPackAuditRunner([FORMULA_FUNCTION_PACK, TEXT_PACK]);

it.each([
  ['=TEXT(0,"??")', '  '],
  ['=TEXT(5,"00")', '05'],
  ['=TEXT(0,"#")', ''],
  ['=LEN(TEXT(0,"#"))', 0],
  ['=TEXT(-0.4,"0")', '0'],
  ['=TEXT(-0.4,"0;(0)")', '(0)'],
  ['=TEXT(-5,"??")', '- 5'],
  ['=LEN(TEXT(1.5,"0.0?"))', 4],
] as const)('preserves placeholder text and length in %s', (formula, expected) => {
  runAuditCase({formula, expected});
});

it('preserves the quoted zero-section literal and its two placeholder spaces in TEXT', () => {
  // Supply the format through a cell: the low-level audit tokenizer uses
  // backslash escapes rather than Excel's doubled quotes in string literals.
  runAuditCase({formula: '=TEXT(0,A1)', cells: {'0,0': '0;-0;"-"??'}, expected: '-  '});
});
