import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  loadPersistedDisplayLanguage,
  loadPersistedShowFormulaBar,
  loadPersistedShowHeadings,
  loadPersistedUiSettings,
  savePersistedDisplayLanguage,
  savePersistedShowFormulaBar,
  savePersistedShowHeadings,
} from "../display-language-persistence";
import {
  getShowFormulaBar,
  resetShowFormulaBar,
  setShowFormulaBar,
} from "../../ui/formula-bar-visibility-model";
import {
  getShowHeadings,
  resetShowHeadings,
} from "../../ui/worksheet-headings-visibility-model";

describe("formula bar UI preference", () => {
  beforeEach(() => {
    vi.stubGlobal("localStorage", {
      getItem: vi.fn(() => null),
      setItem: vi.fn(),
      removeItem: vi.fn(),
      clear: vi.fn(),
    });
    resetShowFormulaBar();
    resetShowHeadings();
  });

  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it("defaults to visible and normalizes invalid persisted values", () => {
    expect(loadPersistedShowFormulaBar()).toBe(true);
    expect(getShowFormulaBar()).toBe(true);

    vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({
      showFormulaBar: "false",
    }));
    expect(loadPersistedShowFormulaBar()).toBe(true);
    expect(loadPersistedUiSettings()).toEqual({});

    vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({
      showFormulaBar: false,
    }));
    expect(resetShowFormulaBar()).toBe(false);
    expect(getShowFormulaBar()).toBe(false);
  });

  it("shares the UI settings record without overwriting display language", () => {
    const values = new Map<string, string>();
    vi.mocked(localStorage.getItem).mockImplementation((key: string) => values.get(key) ?? null);
    vi.mocked(localStorage.setItem).mockImplementation((key: string, value: string) => {
      values.set(key, value);
    });

    savePersistedDisplayLanguage("fr");
    savePersistedShowFormulaBar(false);

    expect(JSON.parse(values.get("msheet-ui-settings") ?? "null")).toEqual({
      displayLanguage: "fr",
      showFormulaBar: false,
    });
    expect(loadPersistedDisplayLanguage()).toBe("fr");
    expect(loadPersistedShowFormulaBar()).toBe(false);

    savePersistedDisplayLanguage("en");
    expect(JSON.parse(values.get("msheet-ui-settings") ?? "null")).toEqual({
      displayLanguage: "en",
      showFormulaBar: false,
    });

    setShowFormulaBar(true);
    expect(JSON.parse(values.get("msheet-ui-settings") ?? "null")).toEqual({
      displayLanguage: "en",
      showFormulaBar: true,
    });
  });

  it("defaults worksheet headings to visible and persists them with UI settings", () => {
    expect(loadPersistedShowHeadings()).toBe(true);
    expect(getShowHeadings()).toBe(true);

    vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({
      showHeadings: "false",
    }));
    expect(loadPersistedShowHeadings()).toBe(true);
    expect(loadPersistedUiSettings()).toEqual({});

    const values = new Map<string, string>();
    vi.mocked(localStorage.getItem).mockImplementation((key: string) => values.get(key) ?? null);
    vi.mocked(localStorage.setItem).mockImplementation((key: string, value: string) => {
      values.set(key, value);
    });

    savePersistedDisplayLanguage("fr");
    savePersistedShowFormulaBar(false);
    savePersistedShowHeadings(false);

    expect(JSON.parse(values.get("msheet-ui-settings") ?? "null")).toEqual({
      displayLanguage: "fr",
      showFormulaBar: false,
      showHeadings: false,
    });
    expect(resetShowHeadings()).toBe(false);
    expect(getShowHeadings()).toBe(false);
  });
});
