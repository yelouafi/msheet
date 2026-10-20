import {expect, it} from "vitest";
import {formatCellScalarValue, stepDisplayFormatFractionDigits} from "../display-format";

it.each([
  ['0.0" item 0"', 12.5, '12.5 item 0'],
  ['"0% E#?,."0.00', 12.5, '0% E#?,.12.50'],
  ['0.0"%"', 12.5, '12.5%'],
  ['0.0%" item 0"', 0.125, '12.5% item 0'],
  ['0.0\\0', 12.5, '12.50'],
  ['0.0" a""0"', 12.5, '12.5 a"0'],
  ['0.0E+00" E0"', 12.5, '1.3E+01 E0'],
  ['# ?/?" item 0"', 1.5, '1 1/2 item 0'],
  ['"id0 "0.0', -12.5, '-id0 12.5'],
  ['0.0;[Red]"loss0 "0.0', -12.5, 'loss0 12.5'],
  // Baseline only, not Excel parity: the display compiler still trims this source
  // and renders its dangling escape as a backslash for negative values. Update
  // these expectations when that separate display behavior is corrected.
  ['#,##0.00_ ;[Red]\\-#,##0.00\\ ', -296.49, '-296.49\\'],
  ['#,##0.00_ ;[Red]\\-#,##0.00\\ ', 1347.56, '1,347.56'],
] as const)("preserves numeric-format literal affixes in %s", (displayFormat, value, expected) => {
  expect(formatCellScalarValue({kind: "number", value}, {displayFormat}, "en-US")).toBe(expected);
});

it("preserves literal meaning while changing decimal places", () => {
  const original = '"id0 "0.0" item 0"';
  const next = stepDisplayFormatFractionDigits(original, 1);
  expect(formatCellScalarValue({kind: "number", value: 12.5}, {displayFormat: next}, "en-US")).toBe('id0 12.50 item 0');
});
