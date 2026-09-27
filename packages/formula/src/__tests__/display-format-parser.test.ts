import { describe, expect, it } from "vitest";
import { parseDisplayFormat } from "../display-format-parser";

describe("display format parser", () => {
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
    ]);
  });
});
