import { describe, expect, it } from "vitest";
import { parseDisplayFormat } from "../display-format-parser";

describe("display format parser", () => {
  it("retains literal whitespace around leading color and condition directives", () => {
    const parsed = parseDisplayFormat(' [Red]0.0 ; [>10]0.0 ');
    expect(parsed.sections).toHaveLength(2);
    expect(parsed.sections[0]).toMatchObject({raw: ' [Red]0.0 ', directivesRaw: '[Red]', body: ' 0.0 ', color: 'Red'});
    expect(parsed.sections[1]).toMatchObject({raw: ' [>10]0.0 ', directivesRaw: '[>10]', body: ' 0.0 ', condition: {comparator: '>', value: 10}});
  });

  it.each([' [h]:mm', ' [$€-407]0.0', ' "[Red]"0.0', ' \\[Red]0.0'])("does not consume non-directive prefix in %s", raw => {
    const parsed = parseDisplayFormat(raw);
    expect(parsed.sections).toHaveLength(1);
    expect(parsed.sections[0]).toMatchObject({raw, directivesRaw: '', body: raw});
    expect(parsed.sections[0].color).toBeUndefined();
  });

  it("parses section directives and body tokens", () => {
    const parsed = parseDisplayFormat("[Red][>=100]$#,##0.00;\"small \"@");

    expect(parsed.sections).toHaveLength(2);
    expect(parsed.sections[0]).toMatchObject({
      directivesRaw: "[Red][>=100]",
      body: "$#,##0.00",
      color: "Red",
      condition: { comparator: ">=", value: 100 },
    });
    expect(parsed.sections[0]?.parts.map((part) => part.kind)).toEqual([
      "literal",
      "number",
      "number",
      "number",
      "number",
      "number",
      "number",
      "number",
      "number",
    ]);
    expect(parsed.sections[1]?.parts).toEqual([
      { kind: "literal", text: "small ", raw: '"small "' },
      { kind: "text", raw: "@" },
    ]);
  });

  it("keeps quoted literals, durations, and date tokens separate", () => {
    const parsed = parseDisplayFormat("\"due \"yyyy-mm-dd [h]:mm:ss");

    expect(parsed.sections[0]?.parts).toEqual([
      { kind: "literal", text: "due ", raw: '"due "' },
      { kind: "date", raw: "yyyy" },
      { kind: "literal", text: "-" },
      { kind: "date", raw: "mm" },
      { kind: "literal", text: "-" },
      { kind: "date", raw: "dd" },
      { kind: "literal", text: " " },
      { kind: "duration", raw: "[h]" },
      { kind: "literal", text: ":" },
      { kind: "date", raw: "mm" },
      { kind: "literal", text: ":" },
      { kind: "date", raw: "ss" },
    ]);
  });

  it("normalizes currency literals, spacing, fill, and short meridiem tokens", () => {
    const parsed = parseDisplayFormat("[$€-407]#,##0.00_) h:mm A/P*-");

    expect(parsed.sections[0]?.parts).toEqual([
      { kind: "literal", text: "€" },
      { kind: "number", raw: "#" },
      { kind: "number", raw: "," },
      { kind: "number", raw: "#" },
      { kind: "number", raw: "#" },
      { kind: "number", raw: "0" },
      { kind: "number", raw: "." },
      { kind: "number", raw: "0" },
      { kind: "number", raw: "0" },
      { kind: "literal", text: "  " },
      { kind: "date", raw: "h" },
      { kind: "literal", text: ":" },
      { kind: "date", raw: "mm" },
      { kind: "literal", text: " " },
      { kind: "date", raw: "A/P" },
      { kind: "fill", char: "-" },
    ]);
  });
});
