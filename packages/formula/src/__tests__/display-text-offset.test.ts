import {expect, it} from "vitest";
import {formatCellDisplay} from "../display-format";

it.each([
  [undefined, "Hello", 0],
  ['0;0;0;"😀@Hello"@"@"', "😀@HelloHello@", 8],
  ['0;0;0;"pre"@" post"', "preHello post", 3],
  ['0;0;0;"N/A"', "N/A", undefined],
  ['0;0;0;@@', "HelloHello", undefined],
  ['0;0;0;*x@', "Hello", undefined],
] as const)("publishes a text offset only for a sole unfilled placeholder: %s", (displayFormat, text, valueOffset) => {
  const display = formatCellDisplay({input: "Hello", value: "Hello", format: {displayFormat}});
  expect(display.text).toBe(text); expect(display.valueOffset).toBe(valueOffset);
});
