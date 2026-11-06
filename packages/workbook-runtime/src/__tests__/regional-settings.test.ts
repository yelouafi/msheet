import {expect, it} from "vitest";
import {normalizeWorkbookRegionalSettings} from "../index";

it("normalizes regional fields and fills the workbook defaults without a name", () => {
  expect(normalizeWorkbookRegionalSettings({locale: "fr-fr", functionLanguage: "fr", dateOrderPreference: "dmy",
    decimalSeparator: ",", thousandsSeparator: " ", currencySymbol: "€"})).toEqual({locale: "fr-FR", functionLanguage: "fr",
    dateOrderPreference: "dmy", decimalSeparator: ",", thousandsSeparator: " ", currencySymbol: "€"});
  expect(normalizeWorkbookRegionalSettings({})).toEqual({locale: "en-US", functionLanguage: "", dateOrderPreference: "browser",
    decimalSeparator: "", thousandsSeparator: "", currencySymbol: ""});
});
it.each([{decimalSeparator: "1"}, {decimalSeparator: ",", thousandsSeparator: ","}, {workbookName: null}, {unknown: "x"},
  {locale: "not_a_locale"}, {functionLanguage: "de"}, {dateOrderPreference: "bad"}, {thousandsSeparator: "xx"}, null, []])(
  "rejects invalid regional settings %j with TypeError", patch => {
    expect(() => normalizeWorkbookRegionalSettings(patch as never)).toThrow(TypeError);
  });
