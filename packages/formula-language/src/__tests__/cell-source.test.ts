import { describe, expect, it } from "vitest";
import { numberBackend, parseNumericInputDetailsWithSeparators } from "@msheet/core/numeric";
import {
  buildCommittedCellInput,
  getLocalizedCellEditorInput,
} from "../cell-source";

describe("cell source input reconstruction", () => {
  it.each([
    ['-4.0e-3', '-0.0'],
    ['-4e-3%', '-0%'],
    ['5.00', '5.00'],
    ['0.50%', '0.50%'],
    ['-0.4', '-0.4'],
    ['1234', '1234'],
    ['10.05e-1', '1.01'],
    ['-10.05e-1', '-1.01'],
  ])('preserves fixed-point edit text for %s', (input, expected) => {
    const parsed = parseNumericInputDetailsWithSeparators(input, {locale: 'en-US'});
    if (!parsed) throw new Error('Expected numeric input');
    const cell = {input, value: parsed.value, source: {
      kind: 'number' as const, fractionDigits: parsed.fractionDigits, isPercent: parsed.isPercent,
    }};
    expect(buildCommittedCellInput(cell, 'en-US')).toBe(expected);
    expect(getLocalizedCellEditorInput(cell, 'en-US')).toBe(expected);
  });

  it('keeps placeholder padding out of localized numeric edit text', () => {
    const cell = {input: '5.00', value: numberBackend.fromNumber(5), source: {
      kind: 'number' as const, fractionDigits: 2, isPercent: false,
    }, format: {displayFormat: '??.??'}};
    expect(buildCommittedCellInput(cell, 'fr-FR')).toBe('5,00');
    expect(getLocalizedCellEditorInput(cell, 'fr-FR')).toBe('5,00');
    expect(getLocalizedCellEditorInput(cell, 'en-US', 'browser', ',')).toBe('5,00');
  });

  it("rebuilds numeric and percent inputs from source metadata", () => {
    expect(buildCommittedCellInput(
      {
        input: "0.5",
        value: numberBackend.fromNumber(0.5),
        source: { kind: "number", fractionDigits: 1, isPercent: false },
      },
      "en-US",
    )).toBe("0.5");

    expect(buildCommittedCellInput(
      {
        input: "50%",
        value: numberBackend.fromNumber(0.5),
        source: { kind: "number", fractionDigits: 0, isPercent: true },
      },
      "en-US",
    )).toBe("50%");
  });

  it("localizes boolean and formula editor inputs", () => {
    expect(buildCommittedCellInput(
      {
        input: "TRUE",
        value: true,
        source: { kind: "boolean" },
      },
      "fr-FR",
      "browser",
      "",
      "fr",
    )).toBe("VRAI");

    expect(getLocalizedCellEditorInput(
      {
        input: "=SUM(TRUE)",
        value: null,
        source: { kind: "formula" },
      },
      "fr-FR",
      "browser",
      ",",
      "fr",
    )).toBe("=SOMME(VRAI)");
  });
});

it.each(['en-US', 'fr-FR'])('reconstructs finite percent sources without overflowing in %s', locale => {
  const cell = {input: '', value: numberBackend.fromNumber(1.7e308),
    source: {kind: 'number' as const, fractionDigits: 1, isPercent: true}};
  expect(buildCommittedCellInput(cell, locale)).toBe(locale === 'fr-FR' ? '1,7e308' : '1.7e308');
  expect(buildCommittedCellInput({...cell, value: numberBackend.fromNumber(1.7e306)}, locale))
    .toBe(locale === 'fr-FR' ? '1,7e308%' : '1.7e308%');
});
