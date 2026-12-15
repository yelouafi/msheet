import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookFontSizeSteps, getWorkbookFormatOptionsReadModel, parseWorkbookFontSizeDraft, stepWorkbookFontSize} from "../workbook-format-options";
import {getWorkbookToolbarFormattingReadModel} from "../workbook-toolbar-formatting";

it("offers the same option lists and font-size bounds for any locale, with the locale's decimal separator", () => {
  expect(getWorkbookFormatOptionsReadModel({locale: "en-US"})).toEqual({
    fontSize: {min: 6, max: 72, default: 13, decimalSeparator: "."},
    wrapStyles: ["overflow", "wrap", "clip"],
    horizontalAligns: ["left", "center", "right"],
    verticalAligns: ["top", "middle", "bottom"],
  });
  expect(getWorkbookFormatOptionsReadModel({locale: "fr-FR"}).fontSize).toEqual({min: 6, max: 72, default: 13, decimalSeparator: ","});
  // An explicit separator setting wins over the locale's.
  expect(getWorkbookFormatOptionsReadModel({locale: "fr-FR", decimalSeparator: "."}).fontSize.decimalSeparator).toBe(".");
});

it("parses typed font sizes: empty resets, sizes round into the bounds, zero and text are invalid", () => {
  const cases: Array<[string, string, ReturnType<typeof parseWorkbookFontSizeDraft>]> = [
    ["", ".", {status: "reset"}],
    ["   ", ",", {status: "reset"}],
    ["18", ".", {status: "valid", fontSize: 18}],
    [" 18 ", ",", {status: "valid", fontSize: 18}],
    ["500", ".", {status: "valid", fontSize: 72}],
    ["2", ".", {status: "valid", fontSize: 6}],
    ["10.5", ".", {status: "valid", fontSize: 11}],
    ["10,5", ",", {status: "valid", fontSize: 11}],
    ["10,4", ",", {status: "valid", fontSize: 10}],
    [",5", ",", {status: "valid", fontSize: 6}],
    ["10,5", ".", {status: "invalid"}],
    ["10.5", ",", {status: "invalid"}],
    ["0", ".", {status: "invalid"}],
    ["0,0", ",", {status: "invalid"}],
    ["-3", ".", {status: "invalid"}],
    ["abc", ".", {status: "invalid"}],
    ["1e1", ".", {status: "invalid"}],
    ["12pt", ".", {status: "invalid"}],
    [".", ".", {status: "invalid"}],
  ];
  expect(cases.map(([draft, separator]) => parseWorkbookFontSizeDraft(draft, separator))).toEqual(cases.map(([, , expected]) => expected));
  expect(cases).toHaveLength(19);
});

it("steps font sizes by one within the bounds, starting from the default size when unset", () => {
  expect(getWorkbookFontSizeSteps(undefined)).toEqual([{delta: -1, fontSize: 12, enabled: true}, {delta: 1, fontSize: 14, enabled: true}]);
  expect(getWorkbookFontSizeSteps(6)).toEqual([{delta: -1, fontSize: 6, enabled: false}, {delta: 1, fontSize: 7, enabled: true}]);
  expect(getWorkbookFontSizeSteps(72)).toEqual([{delta: -1, fontSize: 71, enabled: true}, {delta: 1, fontSize: 72, enabled: false}]);
  expect(getWorkbookFontSizeSteps(20, false)).toEqual([{delta: -1, fontSize: 19, enabled: false}, {delta: 1, fontSize: 21, enabled: false}]);
  expect([stepWorkbookFontSize(undefined, 1), stepWorkbookFontSize(72, 1), stepWorkbookFontSize(6, -1)]).toEqual([14, 72, 6]);
});

it("drives the toolbar's font-size rules and steps from the same model", async () => {
  const session = createWorkbookSession({settings: {locale: "fr-FR"}}, () => {});
  try {
    expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).fontSizeRules).toEqual({min: 6, max: 72, default: 13, decimalSeparator: ","});
    await session.formatSelection({fontSize: 71});
    await session.execute({kind: "session.stepFontSize", delta: 1});
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.fontSize).toBe(72);
    const model = getWorkbookToolbarFormattingReadModel(session.snapshot());
    expect(model.fontSizeSteps.map(step => [step.delta, step.enabled])).toEqual([[-1, true], [1, false]]);
    expect(model.wrapStyles.map(option => option.wrapStyle)).toEqual(["overflow", "wrap", "clip"]);
    expect(model.verticalAligns.map(option => option.verticalAlign)).toEqual(["top", "middle", "bottom"]);
  } finally {session.dispose();}
});
