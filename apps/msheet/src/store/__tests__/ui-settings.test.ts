import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  loadPersistedDisplayLanguage,
  loadPersistedShowFormulaBar,
  loadPersistedShowFormulas,
  loadPersistedShowHeadings,
  loadPersistedUiSettings,
  loadPersistedWorksheetViewMode,
  savePersistedDisplayLanguage,
  savePersistedShowFormulaBar,
  savePersistedShowFormulas,
  savePersistedShowHeadings,
  savePersistedWorksheetViewMode,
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
import {
  getShowFormulas,
  resetShowFormulas,
} from "../../ui/show-formulas-model";
import {
  getWorksheetViewMode,
  resetWorksheetViewMode,
  setWorksheetViewMode,
} from "../../ui/worksheet-view-mode-model";

describe("formula bar UI preference", () => {
  beforeEach(() => {
    vi.stubGlobal("localStorage", {
      getItem: vi.fn(() => null),
      setItem: vi.fn(),
      removeItem: vi.fn(),
      clear: vi.fn(),
    });
    resetShowFormulaBar();
    resetShowFormulas();
    resetShowHeadings();
    resetWorksheetViewMode();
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
    savePersistedShowFormulas(true);

    expect(JSON.parse(values.get("msheet-ui-settings") ?? "null")).toEqual({
      displayLanguage: "fr",
      showFormulaBar: false,
      showFormulas: true,
    });
    expect(loadPersistedDisplayLanguage()).toBe("fr");
    expect(loadPersistedShowFormulaBar()).toBe(false);
    expect(loadPersistedShowFormulas()).toBe(true);

    savePersistedDisplayLanguage("en");
    expect(JSON.parse(values.get("msheet-ui-settings") ?? "null")).toEqual({
      displayLanguage: "en",
      showFormulaBar: false,
      showFormulas: true,
    });

    setShowFormulaBar(true);
    expect(JSON.parse(values.get("msheet-ui-settings") ?? "null")).toEqual({
      displayLanguage: "en",
      showFormulaBar: true,
      showFormulas: true,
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

  it("defaults Show Formulas off and normalizes persisted values", () => {
    expect(loadPersistedShowFormulas()).toBe(false);
    expect(getShowFormulas()).toBe(false);

    vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({
      showFormulas: "true",
    }));
    expect(loadPersistedShowFormulas()).toBe(false);
    expect(loadPersistedUiSettings()).toEqual({});

    vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({
      showFormulas: true,
    }));
    expect(resetShowFormulas()).toBe(true);
    expect(getShowFormulas()).toBe(true);
  });

  it("defaults to Normal view and persists only supported page-layout modes", () => {
    expect(loadPersistedWorksheetViewMode()).toBe("normal");
    expect(getWorksheetViewMode()).toBe("normal");

    vi.mocked(localStorage.getItem).mockReturnValue(JSON.stringify({
      worksheetViewMode: "draft",
    }));
    expect(loadPersistedWorksheetViewMode()).toBe("normal");
    expect(loadPersistedUiSettings()).toEqual({});

    const values = new Map<string, string>();
    vi.mocked(localStorage.getItem).mockImplementation((key: string) => values.get(key) ?? null);
    vi.mocked(localStorage.setItem).mockImplementation((key: string, value: string) => {
      values.set(key, value);
    });

    savePersistedDisplayLanguage("fr");
    savePersistedWorksheetViewMode("page-break-preview");
    expect(resetWorksheetViewMode()).toBe("page-break-preview");
    expect(getWorksheetViewMode()).toBe("page-break-preview");
    expect(JSON.parse(values.get("msheet-ui-settings") ?? "null")).toEqual({
      displayLanguage: "fr",
      worksheetViewMode: "page-break-preview",
    });

    setWorksheetViewMode("page-layout");
    expect(loadPersistedWorksheetViewMode()).toBe("page-layout");
  });
});
