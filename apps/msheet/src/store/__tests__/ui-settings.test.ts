import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  loadPersistedDisplayLanguage,
  loadPersistedUiSettings,
  savePersistedDisplayLanguage,
  updatePersistedUiSettings,
} from "../display-language-persistence";

describe("browser UI preference record", () => {
  beforeEach(() => {
    vi.stubGlobal("navigator", {language: "en-US"});
    vi.stubGlobal("localStorage", {
      getItem: vi.fn(() => null),
      setItem: vi.fn(),
      removeItem: vi.fn(),
      clear: vi.fn(),
    });
  });

  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it("omits unset and invalid formula-bar preferences and preserves valid values", () => {
    expect(loadPersistedUiSettings().showFormulaBar).toBeUndefined();

    vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({
      showFormulaBar: "false",
    }));
    expect(loadPersistedUiSettings().showFormulaBar).toBeUndefined();
    expect(loadPersistedUiSettings()).toEqual({defaultWorkbookSettings: {locale: "en-US", functionLanguage: "", dateOrderPreference: "browser", decimalSeparator: "", thousandsSeparator: "", currencySymbol: ""}});

    vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({
      showFormulaBar: false,
    }));
    expect(loadPersistedUiSettings().showFormulaBar).toBe(false);
  });

  it("keeps only a boolean menu row preference", () => {
    expect(loadPersistedUiSettings().showMenus).toBeUndefined();
    for (const invalid of ["false", 0, null, {}]) {
      vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({showMenus: invalid, showFormulaBar: true}));
      expect(loadPersistedUiSettings()).toMatchObject({showFormulaBar: true});
      expect(loadPersistedUiSettings()).not.toHaveProperty("showMenus");
    }
    vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({showMenus: false}));
    expect(loadPersistedUiSettings().showMenus).toBe(false);
    updatePersistedUiSettings({showFormulaBar: true});
    expect(JSON.parse(vi.mocked(localStorage.setItem).mock.calls.at(-1)![1])).toEqual({showMenus: false, showFormulaBar: true});
  });

  it("shares the UI settings record without overwriting display language", () => {
    const values = new Map<string, string>();
    vi.mocked(localStorage.getItem).mockImplementation((key: string) => values.get(key) ?? null);
    vi.mocked(localStorage.setItem).mockImplementation((key: string, value: string) => {
      values.set(key, value);
    });

    savePersistedDisplayLanguage("fr");
    updatePersistedUiSettings({showFormulaBar: false});
    updatePersistedUiSettings({showFormulas: true});

    expect(JSON.parse(values.get("msheet-ui-settings") ?? "null")).toEqual({
      displayLanguage: "fr",
      showFormulaBar: false,
      showFormulas: true,
    });
    expect(loadPersistedDisplayLanguage()).toBe("fr");
    expect(loadPersistedUiSettings().showFormulaBar).toBe(false);
    expect(loadPersistedUiSettings().showFormulas).toBe(true);

    savePersistedDisplayLanguage("en");
    expect(JSON.parse(values.get("msheet-ui-settings") ?? "null")).toEqual({
      displayLanguage: "en",
      showFormulaBar: false,
      showFormulas: true,
    });

    updatePersistedUiSettings({showFormulaBar: true});
    expect(JSON.parse(values.get("msheet-ui-settings") ?? "null")).toEqual({
      displayLanguage: "en",
      showFormulaBar: true,
      showFormulas: true,
    });
  });

  it("normalizes worksheet-heading preferences and persists them with UI settings", () => {
    expect(loadPersistedUiSettings().showHeadings).toBeUndefined();

    vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({
      showHeadings: "false",
    }));
    expect(loadPersistedUiSettings().showHeadings).toBeUndefined();
    expect(loadPersistedUiSettings()).toEqual({defaultWorkbookSettings: {locale: "en-US", functionLanguage: "", dateOrderPreference: "browser", decimalSeparator: "", thousandsSeparator: "", currencySymbol: ""}});

    const values = new Map<string, string>();
    vi.mocked(localStorage.getItem).mockImplementation((key: string) => values.get(key) ?? null);
    vi.mocked(localStorage.setItem).mockImplementation((key: string, value: string) => {
      values.set(key, value);
    });

    savePersistedDisplayLanguage("fr");
    updatePersistedUiSettings({showFormulaBar: false});
    updatePersistedUiSettings({showHeadings: false});

    expect(JSON.parse(values.get("msheet-ui-settings") ?? "null")).toEqual({
      displayLanguage: "fr",
      showFormulaBar: false,
      showHeadings: false,
    });
  });

  it("normalizes persisted Show Formulas values", () => {
    expect(loadPersistedUiSettings().showFormulas).toBeUndefined();

    vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({
      showFormulas: "true",
    }));
    expect(loadPersistedUiSettings().showFormulas).toBeUndefined();
    expect(loadPersistedUiSettings()).toEqual({defaultWorkbookSettings: {locale: "en-US", functionLanguage: "", dateOrderPreference: "browser", decimalSeparator: "", thousandsSeparator: "", currencySymbol: ""}});

    vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({
      showFormulas: true,
    }));
    expect(loadPersistedUiSettings().showFormulas).toBe(true);
  });

  it("persists only supported page-layout modes", () => {
    expect(loadPersistedUiSettings().worksheetViewMode).toBeUndefined();

    vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({
      worksheetViewMode: "draft",
    }));
    expect(loadPersistedUiSettings().worksheetViewMode).toBeUndefined();
    expect(loadPersistedUiSettings()).toEqual({defaultWorkbookSettings: {locale: "en-US", functionLanguage: "", dateOrderPreference: "browser", decimalSeparator: "", thousandsSeparator: "", currencySymbol: ""}});

    const values = new Map<string, string>();
    vi.mocked(localStorage.getItem).mockImplementation((key: string) => values.get(key) ?? null);
    vi.mocked(localStorage.setItem).mockImplementation((key: string, value: string) => {
      values.set(key, value);
    });

    savePersistedDisplayLanguage("fr");
    updatePersistedUiSettings({worksheetViewMode: "page-break-preview"});
    expect(JSON.parse(values.get("msheet-ui-settings") ?? "null")).toEqual({
      displayLanguage: "fr",
      worksheetViewMode: "page-break-preview",
    });

    updatePersistedUiSettings({worksheetViewMode: "page-layout"});
    expect(loadPersistedUiSettings().worksheetViewMode).toBe("page-layout");
  });
});
