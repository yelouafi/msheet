import {expect, it} from "vitest";
import {formatCellDisplay, stepDisplayFormatFractionDigits as step} from "../display-format";

const accounting = String.raw`_-* #,##0.00\ _F_-;\-* #,##0.00\ _F_-;_-* "-"??\ _F_-;_-@_-`;

it.each([
  ["0E00", "0.0E00", "1.2E03", "1E03"],
  ["0e00", "0.0e00", "1.2E03", "1E03"],
] as const)("steps unsigned scientific exponents and renders the mantissa: %s", (original, increased, upText, downText) => {
  const up = step(original, 1);
  expect(up).toBe(increased);
  expect(formatCellDisplay({input: "1234.5", value: {kind: "number", value: 1234.5}, format: {displayFormat: up}}, "en-US"))
    .toEqual({text: upText});
  const down = step(up, -1);
  expect(down).toBe(original);
  expect(formatCellDisplay({input: "1234.5", value: {kind: "number", value: 1234.5}, format: {displayFormat: down}}, "en-US"))
    .toEqual({text: downText});
});

it.each(["?/8", "??/16", "0/", "0/8"])("preserves fixed-denominator and trailing-slash formats: %s", original => {
  expect(step(original, 1)).toBe(original);
  expect(step(original, -1)).toBe(original);
});

it("recognizes zero dashes only in the third section", () => {
  expect(step('0.00;_-* "-"_-;0.00', 1)).toBe('0.000;_-* "-"_-;0.000');
});

it("steps a filled question run without a dash as an ordinary number", () => {
  expect(step('0.00;-0.00;_-* "x"??_-', 1)).toBe('0.000;-0.000;_-* "x"??.0_-');
});

it("moves the zero-dash question run immediately after the dash", () => {
  expect(step('0.00;-0.00;_-* "-"_x??_-', 1)).toBe('0.000;-0.000;_-* "-"???_x_-');
});

it.each(["[h]:mm:ss.0", "0.0 General"])("keeps the compiled-kind gate for digit-bearing non-number sections: %s", original => {
  expect(step(original, 1)).toBe(original);
});

it.each([
  ['0.0" / item "0', '0.00" / item "0'],
  [String.raw`0.0\/0`, String.raw`0.00\/0`],
] as const)("preserves protected slash tokens while stepping: %s", (original, expected) => {
  expect(step(original, 1)).toBe(expected);
});

it("steps an empty fraction run in either direction", () => {
  expect(step("0.", 1)).toBe("0.0");
  expect(step("0.", -1)).toBe("0");
});

it.each([
  [accounting,
    String.raw`_-* #,##0.000\ _F_-;\-* #,##0.000\ _F_-;_-* "-"???\ _F_-;_-@_-`,
    String.raw`_-* #,##0.0\ _F_-;\-* #,##0.0\ _F_-;_-* "-"?\ _F_-;_-@_-`,
    String.raw`_-* #,##0\ _F_-;\-* #,##0\ _F_-;_-* "-"\ _F_-;_-@_-`],
  [String.raw`_-* #,##0.00\ _€_-;\-* #,##0.00\ _€_-;_-* "-"??\ _€_-;_-@_-`,
    String.raw`_-* #,##0.000\ _€_-;\-* #,##0.000\ _€_-;_-* "-"???\ _€_-;_-@_-`,
    String.raw`_-* #,##0.0\ _€_-;\-* #,##0.0\ _€_-;_-* "-"?\ _€_-;_-@_-`,
    String.raw`_-* #,##0\ _€_-;\-* #,##0\ _€_-;_-* "-"\ _€_-;_-@_-`],
  [String.raw`_-* #,##0.00\ [$€-1]_-;\-* #,##0.00\ [$€-1]_-;_-* "-"??\ [$€-1]_-;_-@_-`,
    String.raw`_-* #,##0.000\ [$€-1]_-;\-* #,##0.000\ [$€-1]_-;_-* "-"???\ [$€-1]_-;_-@_-`,
    String.raw`_-* #,##0.0\ [$€-1]_-;\-* #,##0.0\ [$€-1]_-;_-* "-"?\ [$€-1]_-;_-@_-`,
    String.raw`_-* #,##0\ [$€-1]_-;\-* #,##0\ [$€-1]_-;_-* "-"\ [$€-1]_-;_-@_-`],
  [String.raw`_-* #,##0.00\ _D_h_s_-;\-* #,##0.00\ _D_h_s_-;_-* "-"??\ _D_h_s_-;_-@_-`,
    String.raw`_-* #,##0.000\ _D_h_s_-;\-* #,##0.000\ _D_h_s_-;_-* "-"???\ _D_h_s_-;_-@_-`,
    String.raw`_-* #,##0.0\ _D_h_s_-;\-* #,##0.0\ _D_h_s_-;_-* "-"?\ _D_h_s_-;_-@_-`,
    String.raw`_-* #,##0\ _D_h_s_-;\-* #,##0\ _D_h_s_-;_-* "-"\ _D_h_s_-;_-@_-`],
] as const)("preserves accounting tokens and exact round trips: %s", (original, up, down, zero) => {
  // Excel's button is unprobed: zero-dash alignment is inferred from built-ins 42/44.
  expect(step(original, 1)).toBe(up);
  expect(step(original, -1)).toBe(down);
  expect(step(original, -2)).toBe(zero);
  expect(step(original, -3)).toBe(zero);
  expect(step(up, -1)).toBe(original);
  expect(step(zero, 2)).toBe(original);
});

it.each([
  [1, 1234.5, " 1,234.500   ", {char: " ", index: 1}],
  [1, -1234.5, "-1,234.500   ", {char: " ", index: 1}],
  [1, 0, " -      ", {char: " ", index: 1}],
  [-1, 1234.5, " 1,234.5   ", {char: " ", index: 1}],
  [-1, -1234.5, "-1,234.5   ", {char: " ", index: 1}],
  [-1, 0, " -    ", {char: " ", index: 1}],
  [-2, 1234.5, " 1,235   ", {char: " ", index: 1}],
  [-2, -1234.5, "-1,235   ", {char: " ", index: 1}],
  [-2, 0, " -   ", {char: " ", index: 1}],
  [1, "abc", " abc ", undefined],
] as const)("publishes accounting digits, alignment and fill: %s / %s", (delta, value, text, fill) => {
  const displayFormat = step(accounting, delta);
  expect(formatCellDisplay({input: String(value), value: typeof value === "number" ? {kind: "number", value} : value,
    format: {displayFormat}}, "en-US")).toEqual(fill ? {text, fill} : {text, valueOffset: 1});
});

it.each([
  ["*-0.0", 1, "*-0.00"], ["0.0*-", 1, "0.00*-"], ['"x"*.0.00', 1, '"x"*.0.000'],
  [String.raw`\-0.00_)`, 1, String.raw`\-0.000_)`],
  [String.raw`0.00_);[Red]\(0.00\)`, -1, String.raw`0.0_);[Red]\(0.0\)`],
  ['#,##0.00 "kg"', 1, '#,##0.000 "kg"'],
  ["[Blue][>10]0.0", 1, "[Blue][>10]0.00"],
  [" [Blue][>10]0.0 ", 1, " [Blue][>10]0.00 "],
  ['0.0";0";@', 1, '0.00";0";@'],
  [String.raw`0.0\0`, 1, String.raw`0.00\0`], ["0.0_0", 1, "0.00_0"], ["*00.0", 1, "*00.00"],
  ['"id0 "0.0" item 0"', 1, '"id0 "0.00" item 0"'],
  ["#,##0,", 1, "#,##0.0,"], ['0.0,,"M"', 1, '0.00,,"M"'], ["0.0,", -1, "0,"],
  ["0 %", 1, "0.0 %"], ["0.0E+00", 1, "0.00E+00"], ["0E-00", 1, "0.0E-00"],
  ["0.0E+00", -1, "0E+00"], ["0.0%", 1, "0.00%"], ["0.##%", -1, "0.0%"], ["0.??", 1, "0.000"],
] as const)("rewrites only fraction tokens: %s / %s", (original, delta, expected) => {
  expect(step(original, delta)).toBe(expected);
});

it.each([
  ["General", '0.000;-0.000;"zero";General'],
  ["[Red]General", '0.000;-0.000;"zero";[Red]General'],
  ["m/d/yy", '0.000;-0.000;"zero";m/d/yy'],
  ["h:mm", '0.000;-0.000;"zero";h:mm'],
  ["[h]:mm:ss", '0.000;-0.000;"zero";[h]:mm:ss'],
  ["0.0 s", '0.000;-0.000;"zero";0.0 s'],
  ['"literal"', '0.000;-0.000;"zero";"literal"'],
  ["# ?/?", '0.000;-0.000;"zero";# ?/?'],
  ["0.0/0", '0.000;-0.000;"zero";0.0/0'],
  ["0.0.0", '0.000;-0.000;"zero";0.0.0'],
  ["000-00-0000", '0.000;-0.000;"zero";000-00-0000'],
  ["00 00", '0.000;-0.000;"zero";00 00'],
  ["", '0.000;-0.000;"zero";'],
  ["   ", '0.000;-0.000;"zero";   '],
] as const)("leaves ineligible sections untouched: %s", (original, expected) => {
  expect(step(original, 1)).toBe(original);
  expect(step(`0.00;-0.00;"zero";${original}`, 1)).toBe(expected);
});

it("keeps default, plain-text and zero-delta normalization", () => {
  expect(step(undefined, 1)).toBe("#,##0.000");
  expect(step("@", 1)).toBe("#,##0.000");
  expect(step(undefined, 0)).toBe("#,##0.00");
  expect(step("@", 0)).toBe("@");
  expect(step(accounting, 0)).toBe(accounting);
});

it.each([
  ['0.0;-0.000;_-* "-"??_-', 1, '0.00;-0.0000;_-* "-"??_-'],
  ['0.00;-0.00;_-* "-"0_-', 1, '0.000;-0.000;_-* "-"0.0_-'],
  ['0;-0;_-* "-"_-;_-@_-', 1, '0.0;-0.0;_-* "-"?_-;_-@_-'],
  ['0.00;-0.00;"-"', 1, '0.000;-0.000;"-"'],
  ['0.00;-0.00;"-"??', 1, '0.000;-0.000;"-"??'],
  ['0.00;-0.00;_-* "-"_-;_-@_-', 1, '0.000;-0.000;_-* "-"???_-;_-@_-'],
  [String.raw`0.00;-0.00;_-* \-??_-`, 1, String.raw`0.000;-0.000;_-* \-???_-`],
  ['0.00;-0.00;_-* -??_-', -1, '0.0;-0.0;_-* -?_-'],
  ['_-* #,##0_-;-* #,##0_-;_-* "-"??_-;_-@_-', -1, '_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@_-'],
  ['_-* #,##0_-;-* #,##0_-;_-* "-"??_-;_-@_-', 1, '_-* #,##0.0_-;-* #,##0.0_-;_-* "-"?_-;_-@_-'],
  ['General;-0.00;_-* "-"??_-', 1, 'General;-0.000;_-* "-"??_-'],
  ['00 00;-0.00;_-* "-"??_-', 1, '00 00;-0.000;_-* "-"??_-'],
  ['0.00;-0.00;_-* "-"? ?_-', 1, '0.000;-0.000;_-* "-"? ?_-'],
] as const)("syncs only eligible third-section zero dashes: %s / %s", (original, delta, expected) => {
  expect(step(original, delta)).toBe(expected);
});

it.each([
  [String.raw`_-* #,##0.00\ _€_-;\-* #,##0.00\ _€_-;_-* "-"??\ _€_-;_-@_-`,
    " 1,234.500   ", "-1,234.500   ", " -      "],
  [String.raw`_-* #,##0.00\ [$€-1]_-;\-* #,##0.00\ [$€-1]_-;_-* "-"??\ [$€-1]_-;_-@_-`,
    " 1,234.500 € ", "-1,234.500 € ", " -    € "],
  [String.raw`_-* #,##0.00\ _D_h_s_-;\-* #,##0.00\ _D_h_s_-;_-* "-"??\ _D_h_s_-;_-@_-`,
    " 1,234.500     ", "-1,234.500     ", " -        "],
] as const)("publishes stepped accounting suffixes and fill: %s", (original, positive, negative, zero) => {
  const displayFormat = step(original, 1);
  expect(formatCellDisplay({input: "1234.5", value: {kind: "number", value: 1234.5}, format: {displayFormat}}, "en-US"))
    .toEqual({text: positive, fill: {char: " ", index: 1}});
  expect(formatCellDisplay({input: "-1234.5", value: {kind: "number", value: -1234.5}, format: {displayFormat}}, "en-US"))
    .toEqual({text: negative, fill: {char: " ", index: 1}});
  expect(formatCellDisplay({input: "0", value: {kind: "number", value: 0}, format: {displayFormat}}, "en-US"))
    .toEqual({text: zero, fill: {char: " ", index: 1}});
  expect(formatCellDisplay({input: "abc", value: "abc", format: {displayFormat}}, "en-US")).toEqual({text: " abc ", valueOffset: 1});
});
