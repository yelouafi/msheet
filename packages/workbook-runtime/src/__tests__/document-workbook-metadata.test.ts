import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentWorkbookMetadata } from "../features/document-workbook-metadata";
import { decodeDocumentEvaluation } from "../model/document-evaluation";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const settings = () => ({locale: "fr-FR", functionLanguage: "fr", dateOrderPreference: "dmy", decimalSeparator: ",", thousandsSeparator: " ", currencySymbol: "€", workbookName: "Book"});
const grid = {rows: 100, cols: 20};
const decode = (input: unknown, colors: unknown = []) => decodeDocumentWorkbookMetadata(input, grid, colors, budget());

it("round-trips exported workbook semantics and retained evaluation inputs", async () => {
  const runtime = createWorkbookRuntime({settings: {locale: "fr-FR", functionLanguage: "fr", dateOrderPreference: "dmy", workbookName: "Book"}}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "42"}]})).status).toBe("committed");
  const source = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  const decoded = decodeDocumentWorkbookMetadata(source.settings, source.defaultGrid, source.customColors, budget());
  expect(decoded).toEqual({settings: source.settings, defaultGrid: source.defaultGrid, customColors: source.customColors});
  expect(decodeDocumentEvaluation(source.results.evaluation)).toEqual(source.results.evaluation);
});

it("owns settings and color order, sharing command locale/name/color canonicalization", () => {
  const input = {...settings(), locale: "fr-fr", workbookName: " Book "}, colors = ["#ABC", "#123456"];
  const decoded = decode(input, colors);
  expect(decoded.settings).toEqual(settings());
  expect(decoded.customColors).toEqual(["#aabbcc", "#123456"]);
  input.decimalSeparator = "."; colors.reverse();
  expect(decoded.settings.decimalSeparator).toBe(","); expect(decoded.customColors[0]).toBe("#aabbcc");
  expect(Object.isFrozen(decoded.settings)).toBe(true);
  expect(decode({...settings(), workbookName: null, locale: "en-US", functionLanguage: "", dateOrderPreference: "browser"}).settings.workbookName).toBeNull();
});

it.each([
  {locale: undefined}, {locale: "invalid_locale"}, {functionLanguage: "de"}, {dateOrderPreference: "auto"},
  {decimalSeparator: null}, {thousandsSeparator: "\n"}, {currencySymbol: 1}, {workbookName: " "}, {displayLanguage: "fr"},
].map(patch => ({patch})))("rejects incomplete or invalid persisted settings: $patch", ({patch}) => {
  expect(() => decode({...settings(), ...patch})).toThrow();
});

it("rejects duplicate/invalid colors, invalid default grids and getters", () => {
  for (const colors of [["#ABC", "#aabbcc"], ["invalid"], new Array(19), new Array(1)]) expect(() => decode(settings(), colors)).toThrow(TypeError);
  for (const defaultGrid of [{rows: 0, cols: 1}, {rows: 1.5, cols: 1}, {rows: 1, cols: Number.MAX_SAFE_INTEGER + 1}]) {
    expect(() => decodeDocumentWorkbookMetadata(settings(), defaultGrid, [], budget())).toThrow(TypeError);
  }
  const getter = vi.fn(() => "en-US"), input = settings();
  Object.defineProperty(input, "locale", {get: getter});
  expect(() => decode(input)).toThrow(TypeError);
  const colors = ["#fff"]; Object.defineProperty(colors, "0", {get: getter});
  expect(() => decode(settings(), colors)).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentWorkbookMetadata(settings(), grid, ["#fff", "#000"], budget({maxMaterializedCells: 1}))).toThrow("maxMaterializedCells");
});

it("retains evaluation boundaries and rejects invalid dates, seeds and hidden fields", () => {
  for (const time of [-8640000000000000, 0, 8640000000000000]) {
    expect(decodeDocumentEvaluation({timeZoneOffsetMinutes: 0, time, randomSeed: 4294967295, calculationSemantics: 3})).toEqual({timeZoneOffsetMinutes: 0, time, randomSeed: 4294967295, calculationSemantics: 3});
  }
  for (const patch of [{time: Infinity}, {time: 8640000000000001}, {time: 0.5}, {randomSeed: -1}, {randomSeed: 4294967296}, {randomSeed: 1.5}, {other: true}]) {
    expect(() => decodeDocumentEvaluation({timeZoneOffsetMinutes: 0, time: 0, randomSeed: 0, calculationSemantics: 3, ...patch})).toThrow(TypeError);
  }
  const input = {timeZoneOffsetMinutes: 0, time: 0, randomSeed: 1, calculationSemantics: 3}, decoded = decodeDocumentEvaluation(input);
  input.randomSeed = 99;
  expect(decoded.randomSeed).toBe(1); expect(Object.isFrozen(decoded)).toBe(true);
});
