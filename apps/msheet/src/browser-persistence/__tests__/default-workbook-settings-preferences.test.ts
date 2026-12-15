import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {deriveBrowserWorkbookSettings} from "../default-workbook-settings";

const english = {locale: "en-US", functionLanguage: "", dateOrderPreference: "browser", decimalSeparator: "", thousandsSeparator: "", currencySymbol: ""} as const;
const french = {locale: "fr-FR", functionLanguage: "", dateOrderPreference: "browser", decimalSeparator: "", thousandsSeparator: "", currencySymbol: ""} as const;
let values: Map<string, string>;
let preferences: typeof import("../../store/display-language-persistence");
beforeEach(async () => {
  vi.resetModules();
  values = new Map();
  vi.stubGlobal("navigator", {language: "fr-FR"});
  vi.stubGlobal("localStorage", {
    getItem: (key: string) => values.get(key) ?? null,
    setItem: (key: string, value: string) => {values.set(key, value);},
  });
  preferences = await import("../../store/display-language-persistence");
});
afterEach(() => {vi.unstubAllGlobals(); vi.restoreAllMocks();});

it.each([
  ["fr-FR", french], ["fr-CH", french], ["en-GB", english],
  ["de-DE", {...english, decimalSeparator: ",", thousandsSeparator: "."}],
  ["xx", english], ["", english], [undefined, english], [42, english], ["not a locale!!", english],
])("derives browser regional settings for %s", (language, expected) => {
  vi.stubGlobal("navigator", {language});
  expect(deriveBrowserWorkbookSettings(navigator.language)).toEqual(expected);
  expect(preferences.loadPersistedUiSettings().defaultWorkbookSettings).toEqual(expected);
});

it("ignores an unsupported browser language instead of using the host locale's separators", () => {
  vi.spyOn(Intl.NumberFormat, "supportedLocalesOf").mockReturnValue([]);
  expect(deriveBrowserWorkbookSettings("de-DE")).toEqual(english);
});

it("keeps only differing Intl separators for a matched language", () => {
  expect(deriveBrowserWorkbookSettings("en-ZA", () => [
    {type: "integer", value: "12"}, {type: "group", value: " "}, {type: "integer", value: "345"},
    {type: "decimal", value: "."}, {type: "fraction", value: "6"},
  ])).toEqual({...english, thousandsSeparator: " "});
});

it("does not persist derived settings on load or unrelated UI saves", () => {
  expect(preferences.loadPersistedUiSettings().defaultWorkbookSettings).toEqual(french);
  expect(values.size).toBe(0);
  preferences.updatePersistedUiSettings({showFormulaBar: false});
  expect(values.size).toBe(1);
  expect(JSON.parse(values.get("msheet-ui-settings")!)).toEqual({showFormulaBar: false});
});

it("round trips a default including function language and preserves the shared record in both directions", () => {
  preferences.savePersistedDisplayLanguage("fr");
  preferences.updatePersistedUiSettings({defaultWorkbookSettings: {...french, functionLanguage: "en", dateOrderPreference: "dmy", decimalSeparator: ",", thousandsSeparator: ".", currencySymbol: "CHF"}});
  preferences.savePersistedDisplayLanguage("en");
  preferences.updatePersistedUiSettings({showFormulaBar: false});
  expect(values.size).toBe(1);
  const expected = {displayLanguage: "en", showFormulaBar: false, defaultWorkbookSettings: {...french, functionLanguage: "en", dateOrderPreference: "dmy", decimalSeparator: ",", thousandsSeparator: ".", currencySymbol: "CHF"}};
  expect(JSON.parse(values.get("msheet-ui-settings")!)).toEqual(expected);
  expect(preferences.loadPersistedUiSettings()).toEqual(expected);
});

it.each([
  {decimalSeparator: "1"}, {decimalSeparator: ",", thousandsSeparator: ","},
  {locale: "not a locale!!"}, {locale: 42}, {functionLanguage: false},
  {dateOrderPreference: "bad"}, {currencySymbol: 5}, [], "fr-FR", null,
])("falls back from rejected stored regional settings %j", invalid => {
  values.set("msheet-ui-settings", JSON.stringify({displayLanguage: "en", defaultWorkbookSettings: invalid}));
  expect(preferences.loadPersistedUiSettings()).toEqual({displayLanguage: "en", defaultWorkbookSettings: french});
  expect(JSON.parse(values.get("msheet-ui-settings")!).defaultWorkbookSettings).toEqual(invalid);
});

it("accepts stored BCP-47 locales outside the Settings list and reads other tabs on every operation", () => {
  values.set("msheet-ui-settings", JSON.stringify({defaultWorkbookSettings: {locale: "de-DE"}}));
  expect(preferences.loadPersistedUiSettings().defaultWorkbookSettings).toEqual({...english, locale: "de-DE"});
  values.set("msheet-ui-settings", JSON.stringify({defaultWorkbookSettings: english}));
  expect(preferences.loadPersistedUiSettings().defaultWorkbookSettings).toEqual(english);
});

it.each(["write", "read", "unavailable"])("keeps an explicitly saved default authoritative after storage %s failure", failure => {
  preferences.updatePersistedUiSettings({defaultWorkbookSettings: english, displayLanguage: "en"});
  if (failure === "unavailable") vi.stubGlobal("localStorage", undefined);
  else {
    vi.spyOn(localStorage, "setItem").mockImplementation(() => {throw new Error("storage unavailable");});
    if (failure === "read") vi.spyOn(localStorage, "getItem").mockImplementation(() => {throw new Error("storage unavailable");});
  }
  preferences.updatePersistedUiSettings({defaultWorkbookSettings: {...french, functionLanguage: "fr"}});
  preferences.updatePersistedUiSettings({showFormulaBar: false});
  expect(preferences.loadPersistedUiSettings()).toEqual({displayLanguage: "en", showFormulaBar: false, defaultWorkbookSettings: {...french, functionLanguage: "fr"}});
});

it.each(["save", "read"])("keeps the last explicit default authoritative when only reads fail after a successful %s", source => {
  if (source === "save") preferences.updatePersistedUiSettings({defaultWorkbookSettings: english});
  else values.set("msheet-ui-settings", JSON.stringify({defaultWorkbookSettings: english}));
  expect(preferences.loadPersistedUiSettings().defaultWorkbookSettings).toEqual(english);
  vi.spyOn(localStorage, "getItem").mockImplementation(() => {throw new Error("read unavailable");});

  expect(preferences.loadPersistedUiSettings().defaultWorkbookSettings).toEqual(english);
  expect(values.size).toBe(1);
  expect(JSON.parse(values.get("msheet-ui-settings")!)).toEqual({defaultWorkbookSettings: english});
});


it("falls back from malformed records even after previously reading an explicit default", () => {
  preferences.updatePersistedUiSettings({defaultWorkbookSettings: english});
  values.set("msheet-ui-settings", "{broken");
  expect(preferences.loadPersistedUiSettings().defaultWorkbookSettings).toEqual(french);
  expect(values.size).toBe(1);
  expect(values.get("msheet-ui-settings")).toBe("{broken");
});
