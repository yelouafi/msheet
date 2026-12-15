import { describe, expect, it } from "vitest";
import {
  compileDisplayFormat,
  selectDisplayFormatSection,
} from "../display-format-compiler";

describe("display format compiler", () => {
  it("classifies numeric, literal, and text sections", () => {
    const compiled = compileDisplayFormat("0.00;[Red]-0.00;\"zero\";\"text \"@");

    expect(compiled.sections.map((section) => section.kind)).toEqual([
      "number",
      "number",
      "literal",
      "text",
    ]);
  });

  it("selects positional sections with negative sign suppression", () => {
    const compiled = compileDisplayFormat("0.00;[Red]-0.00;\"zero\";\"text \"@");

    expect(selectDisplayFormatSection(compiled, 12.3)).toMatchObject({
      section: { kind: "number", numericPattern: "0.00" },
      suppressNumericSign: false,
    });
    expect(selectDisplayFormatSection(compiled, -12.3)).toMatchObject({
      section: { kind: "number", numericPattern: "-0.00" },
      suppressNumericSign: true,
    });
    expect(selectDisplayFormatSection(compiled, 0)).toMatchObject({
      section: { kind: "literal" },
      suppressNumericSign: false,
    });
    expect(selectDisplayFormatSection(compiled, "hello")).toMatchObject({
      section: { kind: "text" },
      suppressNumericSign: false,
    });
  });

  it("prefers condition sections before positional fallback", () => {
    const compiled = compileDisplayFormat("[>100]0.0;[<0]-0.0;0.0");

    expect(selectDisplayFormatSection(compiled, 150)).toMatchObject({
      section: { body: "0.0" },
    });
    expect(selectDisplayFormatSection(compiled, -2)).toMatchObject({
      section: { body: "-0.0" },
    });
    expect(selectDisplayFormatSection(compiled, 25)).toMatchObject({
      section: { body: "0.0" },
    });
  });

  it("compiles bracketed currency literals and short meridiem tokens", () => {
    const currencyCompiled = compileDisplayFormat("[$€-407]#,##0.00");
    expect(currencyCompiled.sections[0]).toMatchObject({
      kind: "number",
      numericPattern: "€#,##0.00",
    });

    const timeCompiled = compileDisplayFormat("h:mm A/P");
    const lastPart = timeCompiled.sections[0]?.parts[(timeCompiled.sections[0]?.parts.length ?? 1) - 1];
    expect(lastPart).toMatchObject({
      kind: "date",
      field: "meridiem",
      style: "short",
    });
  });
});

it("compiles date-name locale tags per section and keeps untagged names English", () => {
  const compiled = compileDisplayFormat('[$-fr-FR]mmmm;[$-de-DE]dddd;mmmmm');
  expect(compiled.sections).toHaveLength(3);
  expect(compiled.sections.map(section => section.dateNameLocale)).toEqual(['fr-FR', 'de-DE', undefined]);
});
