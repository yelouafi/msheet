import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { SpreadsheetEngine, type PersistedState } from "../SpreadsheetEngine";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { cellKey } from "@msheet/core/cell-address";
import { MIN_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { createBorderEdgeKey, getCellBorderStyle } from "@msheet/core/borders";
import { unwrapCellValue } from "./helpers/cell-values";
import type { EngineOptions } from "../SpreadsheetEngine";
import { buildDateSerial, buildTimeSerial } from "@msheet/core/temporal";
import { resolveCurrencySymbol } from "../settings";
import { FORMULA_FUNCTION_PACKS as FULL_PRESET_FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { TEST_DOUBLEUP_FUNCTION_PACK } from "../formula/__tests__/helpers/custom-function-pack";
import { createPivotRangeSource } from "../pivot/source";
import { roundTripWorkbookDocument } from "./helpers/workbook-document";

function createEngine(options: Partial<EngineOptions> = {}) {
  return new SpreadsheetEngine({
    persistence: null,
    rows: 20,
    cols: 10,
    ...options,
  });
}

function firstSheetId(engine: SpreadsheetEngine) {
  return engine.getState().sheetOrder[0];
}

function cellValue(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
  col: number,
) {
  return unwrapCellValue(engine.getCellData(sheetId, row, col)?.value ?? null);
}

const forecastEtsSampleValues = [
  2644539,
  2359800,
  2925918,
  3024973,
  3177100,
  3419595,
  3649702,
  3650668,
  3191526,
  3249428,
  2971484,
  3074209,
  2785466,
  2515361,
  3105958,
  3139059,
  3380355,
  3612886,
  3765824,
  3771842,
  3356365,
  3490100,
  3163659,
  3167124,
  2883810,
  2610667,
  3129205,
  3200527,
  3547804,
  3766323,
  3935589,
  3917884,
  3564970,
  3602455,
  3326859,
  3441693,
  3211600,
  2998119,
  3472440,
  3563007,
  3820570,
  4107195,
  4284443,
  4356216,
  3819379,
  3844987,
  3478890,
  3443039,
  3204637,
  2966477,
  3593364,
  3604104,
  3933016,
  4146797,
  4176486,
  4347059,
  3781168,
] as const;

describe("SpreadsheetEngine cell evaluation", () => {
  let engine: SpreadsheetEngine;
  let sheetId: string;

  beforeEach(() => {
    engine = createEngine();
    sheetId = firstSheetId(engine);
  });

  afterEach(() => {
    vi.useRealTimers();
  });

  it("sets scalar cell values", () => {
    engine.setCellInput(sheetId, 0, 0, "42");
    engine.setCellInput(sheetId, 0, 1, "hello");
    engine.setCellInput(sheetId, 0, 2, "TRUE");

    expect(cellValue(engine, sheetId, 0, 0)).toBe(42);
    expect(cellValue(engine, sheetId, 0, 1)).toBe("hello");
    expect(cellValue(engine, sheetId, 0, 2)).toBe(true);
  });

  it("evaluates custom function packs without leaking them into other engine instances", () => {
    const customEngine = createEngine({
      formulaFunctionPacks: [TEST_DOUBLEUP_FUNCTION_PACK],
    });
    const customSheetId = firstSheetId(customEngine);

    customEngine.setCellInput(customSheetId, 0, 0, "=DOUBLEUP(21)");
    expect(cellValue(customEngine, customSheetId, 0, 0)).toBe(42);

    engine.setCellInput(sheetId, 0, 0, "=DOUBLEUP(21)");
    const defaultValue = engine.getCellData(sheetId, 0, 0)?.value;
    expect(defaultValue).toBeInstanceOf(SpreadsheetError);
    expect((defaultValue as SpreadsheetError).type).toBe(ErrorType.NAME);
  });

  it("can opt out of default packs and compose them explicitly", () => {
    const noBuiltinEngine = createEngine({
      includeDefaultFormulaFunctionPacks: false,
    });
    const noBuiltinSheetId = firstSheetId(noBuiltinEngine);

    noBuiltinEngine.setCellInput(noBuiltinSheetId, 0, 0, "=SUM(1,2)");
    const missingBuiltinValue = noBuiltinEngine.getCellData(noBuiltinSheetId, 0, 0)?.value;
    expect(missingBuiltinValue).toBeInstanceOf(SpreadsheetError);
    expect((missingBuiltinValue as SpreadsheetError).type).toBe(ErrorType.NAME);

    const recomposedEngine = createEngine({
      includeDefaultFormulaFunctionPacks: false,
      formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS,
    });
    const recomposedSheetId = firstSheetId(recomposedEngine);

    recomposedEngine.setCellInput(recomposedSheetId, 0, 0, "=SUM(1,2)");
    expect(cellValue(recomposedEngine, recomposedSheetId, 0, 0)).toBe(3);
  });

  it("hydrates formula packs after construction and recalculates existing formulas", () => {
    const lazyEngine = createEngine({
      includeDefaultFormulaFunctionPacks: false,
    });
    const lazySheetId = firstSheetId(lazyEngine);

    lazyEngine.setCellInput(lazySheetId, 0, 0, "1");
    lazyEngine.setCellInput(lazySheetId, 1, 0, "2");
    lazyEngine.setCellInput(lazySheetId, 2, 0, "=SUM(A1:A2)");
    lazyEngine.setCellInput(lazySheetId, 3, 0, "=A3*2");

    const missingFunctionValue = lazyEngine.getCellData(lazySheetId, 2, 0)?.value;
    expect(missingFunctionValue).toBeInstanceOf(SpreadsheetError);
    expect((missingFunctionValue as SpreadsheetError).type).toBe(ErrorType.NAME);

    lazyEngine.setFormulaFunctionPacks(FULL_PRESET_FORMULA_FUNCTION_PACKS);

    expect(cellValue(lazyEngine, lazySheetId, 2, 0)).toBe(3);
    expect(cellValue(lazyEngine, lazySheetId, 3, 0)).toBe(6);
  });

  it("hydrates persisted canonical formulas without reinterpreting localized separators", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => persistedState,
      save: (state: PersistedState) => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };
    const persistedEngine = createEngine({
      persistence,
      includeDefaultFormulaFunctionPacks: false,
      formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS,
      locale: "fr-FR",
      functionLanguage: "fr",
      decimalSeparator: ",",
    });
    const persistedSheetId = firstSheetId(persistedEngine);

    persistedEngine.setCellInput(persistedSheetId, 0, 0, "=SOMME(1;2)");
    const savedState = persistence.load();
    expect(savedState).not.toBeNull();
    if (!savedState) throw new Error("Expected persisted state.");
    expect(savedState.sheets[persistedSheetId].cells[cellKey(0, 0)].input).toBe("=SUM(1,2)");

    const lazyEngine = createEngine({
      persistence,
      includeDefaultFormulaFunctionPacks: false,
      locale: "fr-FR",
      functionLanguage: "fr",
      decimalSeparator: ",",
    });
    const lazySheetId = firstSheetId(lazyEngine);

    expect(lazyEngine.getCellData(lazySheetId, 0, 0)?.input).toBe("=SUM(1,2)");

    lazyEngine.setFormulaFunctionPacks(FULL_PRESET_FORMULA_FUNCTION_PACKS);

    expect(cellValue(lazyEngine, lazySheetId, 0, 0)).toBe(3);
  });

  it("accepts localized French booleans as scalar cell values", () => {
    engine.setCellInput(sheetId, 0, 0, "VRAI");
    engine.setCellInput(sheetId, 0, 1, "FAUX");

    expect(cellValue(engine, sheetId, 0, 0)).toBe(true);
    expect(cellValue(engine, sheetId, 0, 1)).toBe(false);
  });

  it("parses spreadsheet numeric literals while rejecting JS-only ones", () => {
    engine.setCellInput(sheetId, 0, 0, "1e3");
    engine.setCellInput(sheetId, 0, 1, "0x10");
    engine.setCellInput(sheetId, 0, 2, "Infinity");

    expect(cellValue(engine, sheetId, 0, 0)).toBe(1000);
    expect(cellValue(engine, sheetId, 0, 1)).toBe("0x10");
    expect(cellValue(engine, sheetId, 0, 2)).toBe("Infinity");
  });

  it("parses temporal literals into spreadsheet serial numbers", () => {
    engine.setCellInput(sheetId, 0, 0, "1/2/2024");
    engine.setCellInput(sheetId, 0, 1, "15:04:05");
    engine.setCellInput(sheetId, 0, 2, "2024-01-02 15:04:05");

    expect(cellValue(engine, sheetId, 0, 0)).toBe(45293);
    expect(cellValue(engine, sheetId, 0, 1)).toBeCloseTo(0.6278356481481482);
    expect(cellValue(engine, sheetId, 0, 2)).toBeCloseTo(45293.62783564815);
  });

  it("keeps ambiguous non-temporal slash input as text", () => {
    engine.setCellInput(sheetId, 0, 0, "1/2");

    expect(cellValue(engine, sheetId, 0, 0)).toBe("1/2");
  });

  it("parses locale-ordered slash dates using the engine locale", () => {
    const gbEngine = createEngine({ locale: "en-GB" });
    const gbSheetId = firstSheetId(gbEngine);

    gbEngine.setCellInput(gbSheetId, 0, 0, "2/1/2024");

    expect(cellValue(gbEngine, gbSheetId, 0, 0)).toBe(45293);
  });

  it("parses slash dates using the explicit date-order preference", () => {
    const overrideEngine = createEngine({ locale: "en-US", dateOrderPreference: "dmy" });
    const overrideSheetId = firstSheetId(overrideEngine);

    overrideEngine.setCellInput(overrideSheetId, 0, 0, "2/1/2024");

    expect(cellValue(overrideEngine, overrideSheetId, 0, 0)).toBe(45293);
  });

  it("parses localized numeric literals using configured separators", () => {
    const localizedEngine = new SpreadsheetEngine({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "en-US",
      decimalSeparator: ",",
      thousandsSeparator: ".",
    });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "1.234,5");

    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(1234.5);
  });

  it("applies bulk cell writes through the workbook parser", () => {
    const localizedEngine = createEngine({
      locale: "en-US",
      decimalSeparator: ",",
      thousandsSeparator: ".",
    });
    const sheetId = firstSheetId(localizedEngine);

    localizedEngine.writeCells([
      {
        kind: "input",
        sheetId,
        row: 0,
        col: 0,
        input: "1.234,5",
        format: { bold: true },
      },
      {
        kind: "input",
        sheetId,
        row: 0,
        col: 1,
        input: "=A1+1",
      },
      {
        kind: "format",
        sheetId,
        row: 1,
        col: 0,
        format: { italic: true },
      },
    ], { formulaPlan: "rebuild" });

    expect(cellValue(localizedEngine, sheetId, 0, 0)).toBe(1234.5);
    expect(cellValue(localizedEngine, sheetId, 0, 1)).toBe(1235.5);
    expect(localizedEngine.getCellData(sheetId, 0, 0)?.format).toEqual({ bold: true });
    expect(localizedEngine.getCellData(sheetId, 1, 0)).toEqual({
      input: "",
      value: null,
      format: { italic: true },
    });

    localizedEngine.writeCells([
      {
        kind: "clear-input",
        sheetId,
        row: 0,
        col: 0,
      },
      {
        kind: "delete",
        sheetId,
        row: 1,
        col: 0,
      },
    ]);

    expect(localizedEngine.getCellData(sheetId, 0, 0)).toEqual({
      input: "",
      value: null,
      format: { bold: true },
    });
    expect(localizedEngine.getCellData(sheetId, 1, 0)).toBeUndefined();
    expect(cellValue(localizedEngine, sheetId, 0, 1)).toBe(1);
  });

  it("parses percent literals into fractional values and infers optional percent formatting", () => {
    engine.setCellInput(sheetId, 0, 0, "20%");
    engine.setCellInput(sheetId, 0, 1, "20.5%");

    expect(cellValue(engine, sheetId, 0, 0)).toBeCloseTo(0.2);
    expect(engine.getCellData(sheetId, 0, 0)?.format).toMatchObject({
      displayFormat: "0%",
      displayFormatSource: "auto",
    });

    expect(cellValue(engine, sheetId, 0, 1)).toBeCloseTo(0.205);
    expect(engine.getCellData(sheetId, 0, 1)?.format).toMatchObject({
      displayFormat: "0.#%",
      displayFormatSource: "auto",
    });
  });

  it("clears auto-inferred percent formatting when later edits are not percents", () => {
    engine.setCellInput(sheetId, 0, 0, "20%");
    engine.setCellInput(sheetId, 0, 0, "20");

    expect(cellValue(engine, sheetId, 0, 0)).toBe(20);
    expect(engine.getCellData(sheetId, 0, 0)?.format).toBeUndefined();
  });

  it("preserves explicit display formats when percent text is parsed as a number", () => {
    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      displayFormat: "0.00%",
    });

    engine.setCellInput(sheetId, 0, 0, "20%");

    expect(cellValue(engine, sheetId, 0, 0)).toBeCloseTo(0.2);
    expect(engine.getCellData(sheetId, 0, 0)?.format).toEqual({
      displayFormat: "0.00%",
    });
  });

  it("preserves committed text when separator settings change", () => {
    engine.setCellInput(sheetId, 0, 0, "1.234,5");

    expect(cellValue(engine, sheetId, 0, 0)).toBe("1.234,5");

    engine.setSettings({
      decimalSeparator: ",",
      thousandsSeparator: ".",
    });

    expect(cellValue(engine, sheetId, 0, 0)).toBe("1.234,5");
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("1.234,5");
  });

  it("preserves committed date semantics when locale settings change", () => {
    const localizedEngine = createEngine({ locale: "en-US" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "2/1/2024");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "=SUM(1,2)");

    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(buildDateSerial(2024, 2, 1));
    expect(localizedEngine.getCellData(localizedSheetId, 0, 1)?.input).toBe("=SUM(1,2)");

    localizedEngine.setSettings({ locale: "fr-FR" });

    expect(localizedEngine.getLocale()).toBe("fr-FR");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(buildDateSerial(2024, 2, 1));
    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("1/2/2024");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 1)?.input).toBe("=SUM(1,2)");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 1)).toBe(3);
  });

  it("keeps function language on auto until explicitly overridden", () => {
    const localizedEngine = createEngine({ locale: "en-US" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "TRUE");
    localizedEngine.setSettings({ locale: "fr-FR" });

    expect(localizedEngine.getLocale()).toBe("fr-FR");
    expect(localizedEngine.getSettings().functionLanguage).toBe("");
    expect(localizedEngine.getResolvedFunctionLanguage()).toBe("fr");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("VRAI");

    localizedEngine.setSettings({ functionLanguage: "fr" });

    expect(localizedEngine.getSettings().functionLanguage).toBe("fr");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("VRAI");
  });

  it("preserves space thousands separators in settings", () => {
    engine.setSettings({
      decimalSeparator: ",",
      thousandsSeparator: " ",
    });
    engine.setCellInput(sheetId, 0, 0, "1 234,5");

    expect(engine.getSettings().thousandsSeparator).toBe(" ");
    expect(cellValue(engine, sheetId, 0, 0)).toBe(1234.5);
  });

  it("preserves the configured currency symbol in settings", () => {
    engine.setSettings({
      currencySymbol: "€",
    });

    expect(engine.getSettings().currencySymbol).toBe("€");
  });

  it("preserves an empty currency symbol as an auto-locale setting", () => {
    engine.setSettings({
      locale: "fr-FR",
      currencySymbol: "",
    });

    expect(engine.getSettings().currencySymbol).toBe("");
    expect(resolveCurrencySymbol(engine.getLocale(), engine.getSettings().currencySymbol)).toBe("€");
  });

  it("persists custom colors with the document", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => persistedState,
      save: (state: PersistedState) => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };

    const persistedEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });

    persistedEngine.rememberCustomColor("#123456");
    persistedEngine.rememberCustomColor("#abcdef");
    persistedEngine.rememberCustomColor("#123456");

    expect(persistedEngine.getCustomColors()).toEqual(["#123456", "#abcdef"]);
    const savedState = persistence.load();
    expect(savedState).not.toBeNull();
    if (!savedState) {
      throw new Error("Expected persisted state to be saved");
    }
    expect(savedState.customColors).toEqual(["#123456", "#abcdef"]);

    const restoredEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });

    expect(restoredEngine.getCustomColors()).toEqual(["#123456", "#abcdef"]);
  });

  it("persists manual and filter-hidden row visibility with the document", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => persistedState,
      save: (state: PersistedState) => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };

    const persistedEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const persistedSheetId = firstSheetId(persistedEngine);

    expect(persistedEngine.hideRows(persistedSheetId, 2)).toBe(true);
    expect(persistedEngine.setFilteredRows(persistedSheetId, [4, 6])).toBe(true);

    const savedState = persistence.load();
    expect(savedState).not.toBeNull();
    if (!savedState) {
      throw new Error("Expected persisted state to be saved");
    }
    expect(savedState.sheets[persistedSheetId].hiddenRows?.[2]).toBe(true);
    expect(savedState.sheets[persistedSheetId].filteredRows?.[4]).toBe(true);

    const restoredEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const restoredSheetId = firstSheetId(restoredEngine);

    expect(restoredEngine.isRowManuallyHidden(restoredSheetId, 2)).toBe(true);
    expect(restoredEngine.isRowFiltered(restoredSheetId, 4)).toBe(true);
    expect(restoredEngine.isRowHidden(restoredSheetId, 4)).toBe(true);
  });

  it("persists range filters and reapplies them after restoring the document", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => persistedState,
      save: (state: PersistedState) => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };

    const persistedEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const persistedSheetId = firstSheetId(persistedEngine);
    persistedEngine.setCellInput(persistedSheetId, 0, 0, "Name");
    persistedEngine.setCellInput(persistedSheetId, 1, 0, "Alpha");
    persistedEngine.setCellInput(persistedSheetId, 2, 0, "Beta");

    expect(persistedEngine.applyRangeFilter(
      persistedSheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 0 },
      },
      { 0: { type: "contains", value: "alp" } },
    )).toBe(true);

    const savedState = persistence.load();
    if (!savedState) {
      throw new Error("Expected persisted state to be saved");
    }
    expect(savedState.sheets[persistedSheetId].filters?.criteria[0]).toEqual({
      type: "contains",
      value: "alp",
    });

    const restoredEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const restoredSheetId = firstSheetId(restoredEngine);
    expect(restoredEngine.getState().sheets[restoredSheetId].filters?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 2, col: 0 },
    });
    expect(restoredEngine.getState().sheets[restoredSheetId].filteredRows).toEqual({ 2: true });
  });

  it("persists multi-select value-list filters", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => persistedState,
      save: (state: PersistedState) => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };

    const persistedEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const persistedSheetId = firstSheetId(persistedEngine);
    persistedEngine.setCellInput(persistedSheetId, 0, 0, "Status");
    persistedEngine.setCellInput(persistedSheetId, 1, 0, "Open");
    persistedEngine.setCellInput(persistedSheetId, 2, 0, "Closed");
    persistedEngine.setCellInput(persistedSheetId, 3, 0, "Pending");

    expect(persistedEngine.applyRangeFilter(
      persistedSheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 0 },
      },
      { 0: { type: "oneOf", values: ["Closed", "Open"] } },
    )).toBe(true);

    const savedState = persistence.load();
    if (!savedState) {
      throw new Error("Expected persisted state to be saved");
    }
    expect(savedState.sheets[persistedSheetId].filters?.criteria[0]).toEqual({
      type: "oneOf",
      values: ["Closed", "Open"],
    });

    const restoredEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const restoredSheetId = firstSheetId(restoredEngine);
    expect(restoredEngine.getState().sheets[restoredSheetId].filteredRows).toEqual({ 3: true });
  });

  it("persists color filters and reapplies them after restoring the document", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => persistedState,
      save: (state: PersistedState) => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };

    const persistedEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const persistedSheetId = firstSheetId(persistedEngine);
    persistedEngine.setCellInput(persistedSheetId, 0, 0, "Status");
    persistedEngine.setCellInput(persistedSheetId, 1, 0, "Open");
    persistedEngine.setCellInput(persistedSheetId, 2, 0, "Closed");
    persistedEngine.setCellInput(persistedSheetId, 3, 0, "Pending");
    persistedEngine.formatCells(persistedSheetId, [{ row: 1, col: 0 }, { row: 3, col: 0 }], {
      bgColor: "#34A853",
    });

    expect(persistedEngine.applyRangeFilter(
      persistedSheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 0 },
      },
      { 0: { type: "color", target: "bgColor", color: "#34A853" } },
    )).toBe(true);

    const savedState = persistence.load();
    if (!savedState) {
      throw new Error("Expected persisted state to be saved");
    }
    expect(savedState.sheets[persistedSheetId].filters?.criteria[0]).toEqual({
      type: "color",
      target: "bgColor",
      color: "#34a853",
    });

    const restoredEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const restoredSheetId = firstSheetId(restoredEngine);
    expect(restoredEngine.getState().sheets[restoredSheetId].filteredRows).toEqual({ 2: true });
  });

  it("persists color sorts for filter ranges and records no-op color sorts", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => persistedState,
      save: (state: PersistedState) => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };

    const persistedEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const persistedSheetId = firstSheetId(persistedEngine);
    persistedEngine.setCellInput(persistedSheetId, 0, 0, "Status");
    persistedEngine.setCellInput(persistedSheetId, 1, 0, "Open");
    persistedEngine.setCellInput(persistedSheetId, 2, 0, "Closed");
    persistedEngine.setCellInput(persistedSheetId, 3, 0, "Pending");
    persistedEngine.formatCells(persistedSheetId, [{ row: 1, col: 0 }], {
      bgColor: "#34A853",
    });

    expect(persistedEngine.applyRangeFilter(
      persistedSheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 0 },
      },
      {},
    )).toBe(true);
    expect(persistedEngine.sortFilterByColor(
      persistedSheetId,
      0,
      "bgColor",
      "#34A853",
    )).toBe(true);

    const savedState = persistence.load();
    if (!savedState) {
      throw new Error("Expected persisted state to be saved");
    }
    expect(savedState.sheets[persistedSheetId].filters?.sort).toEqual({
      kind: "color",
      col: 0,
      target: "bgColor",
      color: "#34a853",
    });

    const restoredEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const restoredSheetId = firstSheetId(restoredEngine);
    expect(restoredEngine.getState().sheets[restoredSheetId].filters?.sort).toEqual({
      kind: "color",
      col: 0,
      target: "bgColor",
      color: "#34a853",
    });
  });

  it("sorts filter-style ranges while translating localized formulas", () => {
    const localizedEngine = new SpreadsheetEngine({
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      functionLanguage: "fr",
    });
    const localizedSheetId = firstSheetId(localizedEngine);
    localizedEngine.setCellInput(localizedSheetId, 0, 0, "Valeur");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "Formule");
    localizedEngine.setCellInput(localizedSheetId, 1, 0, "2");
    localizedEngine.setCellInput(localizedSheetId, 1, 1, "=SOMME(A2;1)");
    localizedEngine.setCellInput(localizedSheetId, 2, 0, "1");
    localizedEngine.setCellInput(localizedSheetId, 2, 1, "=SOMME(A3;1)");

    expect(localizedEngine.applyRangeFilter(
      localizedSheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 1 },
      },
      {},
    )).toBe(true);
    expect(localizedEngine.sortFilterByColumn(
      localizedSheetId,
      0,
      "asc",
    )).toBe(true);

    expect(localizedEngine.getCellData(localizedSheetId, 1, 0)?.input).toBe("1");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 1)?.input).toBe("=SUM(A2,1)");
    expect(cellValue(localizedEngine, localizedSheetId, 1, 1)).toBe(2);
    expect(localizedEngine.getCellData(localizedSheetId, 2, 0)?.input).toBe("2");
    expect(localizedEngine.getCellData(localizedSheetId, 2, 1)?.input).toBe("=SUM(A3,1)");
    expect(cellValue(localizedEngine, localizedSheetId, 2, 1)).toBe(3);
  });

  it("persists locale with the document settings", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => persistedState,
      save: (state: PersistedState) => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };

    const persistedEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
      locale: "en-US",
    });

    persistedEngine.setSettings({ locale: "fr-FR" });

    const savedState = persistence.load();
    if (!savedState) {
      throw new Error("Expected persisted state to be saved");
    }
    expect(savedState.locale).toBe("fr-FR");

    const restoredEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });

    expect(restoredEngine.getLocale()).toBe("fr-FR");
  });

  it("persists function language with the document settings", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => persistedState,
      save: (state: PersistedState) => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };

    const persistedEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
    });

    persistedEngine.setSettings({ functionLanguage: "en" });

    const savedState = persistence.load();
    if (!savedState) {
      throw new Error("Expected persisted state to be saved");
    }
    expect(savedState.functionLanguage).toBe("en");

    const restoredEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });

    expect(restoredEngine.getSettings().functionLanguage).toBe("en");
  });

  it("rehydrates committed scalar semantics without reparsing old locale text", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => persistedState,
      save: (state: PersistedState) => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };

    const persistedEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
      locale: "en-US",
    });
    const persistedSheetId = firstSheetId(persistedEngine);

    persistedEngine.setCellInput(persistedSheetId, 0, 0, "2/1/2024");
    persistedEngine.setCellInput(persistedSheetId, 0, 1, "20%");

    const restoredEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
    });
    const restoredSheetId = firstSheetId(restoredEngine);

    expect(cellValue(restoredEngine, restoredSheetId, 0, 0)).toBe(buildDateSerial(2024, 2, 1));
    expect(restoredEngine.getCellData(restoredSheetId, 0, 0)?.input).toBe("1/2/2024");
    expect(cellValue(restoredEngine, restoredSheetId, 0, 1)).toBe(0.2);
    expect(restoredEngine.getCellData(restoredSheetId, 0, 1)?.input).toBe("20%");
  });

  it("clears a cell when the input becomes empty", () => {
    engine.setCellInput(sheetId, 0, 0, "42");
    engine.setCellInput(sheetId, 0, 0, "");

    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
  });

  it("evaluates formulas and recalculates dependencies", () => {
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "20");
    engine.setCellInput(sheetId, 0, 2, "=A1+B1");
    expect(cellValue(engine, sheetId, 0, 2)).toBe(30);

    engine.setCellInput(sheetId, 0, 0, "5");
    expect(cellValue(engine, sheetId, 0, 2)).toBe(25);
  });

  it("evaluates percent literals inside formulas", () => {
    engine.setCellInput(sheetId, 0, 0, "200");
    engine.setCellInput(sheetId, 0, 1, "=A1 * 20%");

    expect(cellValue(engine, sheetId, 0, 1)).toBe(40);
  });

  it("evaluates exponentiation inside formulas", () => {
    engine.setCellInput(sheetId, 0, 0, "12");
    engine.setCellInput(sheetId, 0, 1, "=A1^2");

    expect(cellValue(engine, sheetId, 0, 1)).toBe(144);
  });

  it("applies postfix percent to formula expressions", () => {
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "=A1+5");
    engine.setCellInput(sheetId, 0, 2, "=(A1+5)%");

    expect(cellValue(engine, sheetId, 0, 2)).toBe(0.15);
  });

  it("treats a leading plus as formula shorthand and canonicalizes storage", () => {
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "20");
    engine.setCellInput(sheetId, 0, 2, "+A1+B1");

    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("=A1+B1");
    expect(cellValue(engine, sheetId, 0, 2)).toBe(30);
  });

  it("canonicalizes English function aliases on storage", () => {
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "20");
    engine.setCellInput(sheetId, 0, 2, "=AVG(A1:B1)");

    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("=AVERAGE(A1:B1)");
    expect(cellValue(engine, sheetId, 0, 2)).toBe(15);
  });

  it("canonicalizes localized French formulas on storage", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "10");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "20");
    localizedEngine.setCellInput(localizedSheetId, 0, 2, "=SOMME(A1;B1)");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 2)?.input).toBe("=SUM(A1,B1)");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 2)).toBe(30);
  });

  it("canonicalizes decimal comma formulas outside function calls", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "=1,5+2");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("=1.5+2");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(3.5);
  });

  it("canonicalizes decimal commas inside semicolon-separated function calls", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "=SOMME(1,5;2)");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("=SUM(1.5,2)");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(3.5);
  });

  it("evaluates localized array formulas and canonicalizes French aliases", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "1");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "4");
    localizedEngine.setCellInput(localizedSheetId, 1, 0, "2");
    localizedEngine.setCellInput(localizedSheetId, 1, 1, "3");
    localizedEngine.setCellInput(localizedSheetId, 0, 3, "=SOMME(DANSCOL(A1:B2))");
    localizedEngine.setCellInput(localizedSheetId, 1, 3, "=SOMME(ASSEMB.H(A1:A2;B1:B2))");
    localizedEngine.setCellInput(localizedSheetId, 2, 3, "=SOMME(PRENDRE(TRIER(A1:B2;2;-1);1;2))");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 3)?.input).toBe("=SUM(TOCOL(A1:B2))");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 3)?.input).toBe("=SUM(HSTACK(A1:A2,B1:B2))");
    expect(localizedEngine.getCellData(localizedSheetId, 2, 3)?.input).toBe("=SUM(TAKE(SORT(A1:B2,2,-1),1,2))");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 3)).toBe(10);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 3)).toBe(10);
    expect(cellValue(localizedEngine, localizedSheetId, 2, 3)).toBe(5);
  });

  it("evaluates locale-aware conversion functions and canonicalizes French aliases", () => {
    const localizedEngine = createEngine({
      locale: "fr-FR",
      decimalSeparator: ",",
      thousandsSeparator: ".",
    });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, '=CNUM("1.234,5")');
    localizedEngine.setCellInput(localizedSheetId, 0, 1, '=DATEVAL("02/01/2024 15:04:05")');
    localizedEngine.setCellInput(localizedSheetId, 0, 2, '=TEMPSVAL("02/01/2024 15:04:05")');

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe('=VALUE("1.234,5")');
    expect(localizedEngine.getCellData(localizedSheetId, 0, 1)?.input).toBe('=DATEVALUE("02/01/2024 15:04:05")');
    expect(localizedEngine.getCellData(localizedSheetId, 0, 2)?.input).toBe('=TIMEVALUE("02/01/2024 15:04:05")');
    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(1234.5);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 1)).toBe(45293);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 2)).toBeCloseTo(buildTimeSerial(15, 4, 5));
  });

  it("evaluates criteria aggregate functions and canonicalizes French aliases", () => {
    const localizedEngine = createEngine({
      locale: "fr-FR",
      decimalSeparator: ",",
    });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "pommes");
    localizedEngine.setCellInput(localizedSheetId, 1, 0, "poires");
    localizedEngine.setCellInput(localizedSheetId, 2, 0, "pomelos");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "Tom");
    localizedEngine.setCellInput(localizedSheetId, 1, 1, "Tom");
    localizedEngine.setCellInput(localizedSheetId, 2, 1, "Sarah");
    localizedEngine.setCellInput(localizedSheetId, 0, 2, "10");
    localizedEngine.setCellInput(localizedSheetId, 1, 2, "20");
    localizedEngine.setCellInput(localizedSheetId, 2, 2, "30");

    localizedEngine.setCellInput(localizedSheetId, 0, 3, '=SOMME.SI(A1:A3;"po*";C1:C3)');
    localizedEngine.setCellInput(localizedSheetId, 1, 3, '=NB.SI(A1:A3;"po*")');
    localizedEngine.setCellInput(localizedSheetId, 2, 3, '=SOMME.SI.ENS(C1:C3;A1:A3;"po*";B1:B3;"Tom")');
    localizedEngine.setCellInput(localizedSheetId, 3, 3, '=MOYENNE.SI.ENS(C1:C3;A1:A3;"po*";B1:B3;"Tom")');
    localizedEngine.setCellInput(localizedSheetId, 4, 3, '=SOUS.TOTAL(9;C1:C3)');

    expect(localizedEngine.getCellData(localizedSheetId, 0, 3)?.input).toBe('=SUMIF(A1:A3,"po*",C1:C3)');
    expect(localizedEngine.getCellData(localizedSheetId, 1, 3)?.input).toBe('=COUNTIF(A1:A3,"po*")');
    expect(localizedEngine.getCellData(localizedSheetId, 2, 3)?.input).toBe('=SUMIFS(C1:C3,A1:A3,"po*",B1:B3,"Tom")');
    expect(localizedEngine.getCellData(localizedSheetId, 3, 3)?.input).toBe('=AVERAGEIFS(C1:C3,A1:A3,"po*",B1:B3,"Tom")');
    expect(localizedEngine.getCellData(localizedSheetId, 4, 3)?.input).toBe('=SUBTOTAL(9,C1:C3)');

    expect(cellValue(localizedEngine, localizedSheetId, 0, 3)).toBe(60);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 3)).toBe(3);
    expect(cellValue(localizedEngine, localizedSheetId, 2, 3)).toBe(30);
    expect(cellValue(localizedEngine, localizedSheetId, 3, 3)).toBe(15);
    expect(cellValue(localizedEngine, localizedSheetId, 4, 3)).toBe(60);
  });

  it("evaluates database criteria formulas under a non-field criteria label", () => {
    engine.setCellInput(sheetId, 0, 0, "Tree");
    engine.setCellInput(sheetId, 0, 1, "Yield");
    engine.setCellInput(sheetId, 1, 0, "Apple");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Pear");
    engine.setCellInput(sheetId, 2, 1, "20");
    engine.setCellInput(sheetId, 3, 0, "Apple");
    engine.setCellInput(sheetId, 3, 1, "14");
    engine.setCellInput(sheetId, 4, 0, "Cherry");
    engine.setCellInput(sheetId, 4, 1, "9");

    engine.setCellInput(sheetId, 0, 3, "Match");
    engine.setCellInput(sheetId, 1, 3, '=A2="Apple"');
    engine.setCellInput(sheetId, 0, 4, '=DSUM(A1:B5,"Yield",D1:D2)');

    expect(cellValue(engine, sheetId, 0, 4)).toBe(24);
  });

  it("evaluates regression functions when optional middle arguments are explicitly omitted", () => {
    engine.setCellInput(sheetId, 0, 0, '=INDEX(LINEST({2;4;6;8},,FALSE),1,1)');
    engine.setCellInput(sheetId, 0, 1, '=INDEX(LOGEST({2;4;8;16},,FALSE),1,2)');
    engine.setCellInput(sheetId, 0, 2, '=INDEX(TREND({2;4;6;8},,{5;6}),2,1)');
    engine.setCellInput(sheetId, 0, 3, '=INDEX(GROWTH({2;4;8;16},,{5;6}),2,1)');

    expect(cellValue(engine, sheetId, 0, 0)).toBe(2);
    expect(cellValue(engine, sheetId, 0, 1)).toBe(1);
    expect(cellValue(engine, sheetId, 0, 2)).toBe(12);
    expect(cellValue(engine, sheetId, 0, 3)).toBe(64);
  });

  it("pairs PROB x_range and prob_range entries by shared cell position", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 3, 0, "4");
    engine.setCellInput(sheetId, 0, 1, "0.2");
    engine.setCellInput(sheetId, 2, 1, "0.3");
    engine.setCellInput(sheetId, 3, 1, "0.5");
    engine.setCellInput(sheetId, 0, 3, "=PROB(A1:A4,B1:B4,2,4)");

    let value = engine.getCellData(sheetId, 0, 3)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.NUM);

    engine.setCellInput(sheetId, 1, 1, "0.3");

    value = engine.getCellData(sheetId, 0, 3)?.value;
    expect(unwrapCellValue(value ?? null)).toBeCloseTo(0.8);
  });

  it("evaluates AGGREGATE with ignore-errors behavior", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "=NA()");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 0, 1, "=AGGREGATE(9,6,A1:A3)");
    engine.setCellInput(sheetId, 1, 1, "=AGGREGATE(9,4,A1:A3)");

    expect(cellValue(engine, sheetId, 0, 1)).toBe(4);
    expect(engine.getCellData(sheetId, 1, 1)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 1)?.value as SpreadsheetError).type).toBe(ErrorType.NA);
  });

  it("evaluates every AGGREGATE function code", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "2");
    engine.setCellInput(sheetId, 3, 0, "4");
    engine.setCellInput(sheetId, 4, 0, "5");
    engine.setCellInput(sheetId, 5, 0, "");
    engine.setCellInput(sheetId, 6, 0, "hello");

    const expectations = [
      [1, 2.8],
      [2, 5],
      [3, 6],
      [4, 5],
      [5, 1],
      [6, 80],
      [7, Math.sqrt(2.7)],
      [8, Math.sqrt(2.16)],
      [9, 14],
      [10, 2.7],
      [11, 2.16],
      [12, 2],
      [13, 2],
      [14, 4, 2],
      [15, 2, 2],
      [16, 4, 0.75],
      [17, 4, 3],
      [18, 4.5, 0.75],
      [19, 4.5, 3],
    ] as const;

    for (const [index, [functionNum, , extraArg]] of expectations.entries()) {
      const formula = extraArg === undefined
        ? `=AGGREGATE(${functionNum},6,A1:A7)`
        : `=AGGREGATE(${functionNum},6,A1:A7,${extraArg})`;
      engine.setCellInput(sheetId, index, 1, formula);
    }

    for (const [index, [, expected]] of expectations.entries()) {
      expect(cellValue(engine, sheetId, index, 1)).toBeCloseTo(expected);
    }
  });

  it("evaluates every SUBTOTAL function code and 100-series variant", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 3, 0, "");
    engine.setCellInput(sheetId, 4, 0, "hello");

    const expectations = [
      [1, 2],
      [2, 3],
      [3, 4],
      [4, 3],
      [5, 1],
      [6, 6],
      [7, 1],
      [8, Math.sqrt(2 / 3)],
      [9, 6],
      [10, 1],
      [11, 2 / 3],
    ] as const;

    for (const [index, [functionNum]] of expectations.entries()) {
      engine.setCellInput(sheetId, index, 1, `=SUBTOTAL(${functionNum},A1:A5)`);
      engine.setCellInput(sheetId, index, 2, `=SUBTOTAL(${functionNum + 100},A1:A5)`);
    }

    for (const [index, [, expected]] of expectations.entries()) {
      expect(cellValue(engine, sheetId, index, 1)).toBeCloseTo(expected);
      expect(cellValue(engine, sheetId, index, 2)).toBeCloseTo(expected);
    }
  });

  it("recalculates SUBTOTAL and AGGREGATE when rows are hidden or filtered", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 3, 0, "4");
    engine.setCellInput(sheetId, 0, 1, "=SUBTOTAL(9,A1:A4)");
    engine.setCellInput(sheetId, 1, 1, "=SUBTOTAL(109,A1:A4)");
    engine.setCellInput(sheetId, 2, 1, "=AGGREGATE(9,5,A1:A4)");
    engine.setCellInput(sheetId, 3, 1, "=AGGREGATE(9,4,A1:A4)");
    engine.setCellInput(sheetId, 0, 2, "=SUBTOTAL(10,A1:A4)");
    engine.setCellInput(sheetId, 1, 2, "=SUBTOTAL(110,A1:A4)");

    expect(cellValue(engine, sheetId, 0, 1)).toBe(10);
    expect(cellValue(engine, sheetId, 1, 1)).toBe(10);
    expect(cellValue(engine, sheetId, 2, 1)).toBe(10);
    expect(cellValue(engine, sheetId, 3, 1)).toBe(10);
    expect(cellValue(engine, sheetId, 0, 2)).toBeCloseTo(5 / 3);
    expect(cellValue(engine, sheetId, 1, 2)).toBeCloseTo(5 / 3);

    expect(engine.hideRows(sheetId, 1)).toBe(true);
    expect(cellValue(engine, sheetId, 0, 1)).toBe(10);
    expect(cellValue(engine, sheetId, 1, 1)).toBe(8);
    expect(cellValue(engine, sheetId, 2, 1)).toBe(8);
    expect(cellValue(engine, sheetId, 3, 1)).toBe(10);
    expect(cellValue(engine, sheetId, 0, 2)).toBeCloseTo(5 / 3);
    expect(cellValue(engine, sheetId, 1, 2)).toBeCloseTo(7 / 3);

    expect(engine.setFilteredRows(sheetId, [2])).toBe(true);
    expect(cellValue(engine, sheetId, 0, 1)).toBe(7);
    expect(cellValue(engine, sheetId, 1, 1)).toBe(5);
    expect(cellValue(engine, sheetId, 2, 1)).toBe(5);
    expect(cellValue(engine, sheetId, 3, 1)).toBe(10);
    expect(cellValue(engine, sheetId, 0, 2)).toBeCloseTo(7 / 3);
    expect(cellValue(engine, sheetId, 1, 2)).toBeCloseTo(4.5);

    engine.setCellInput(sheetId, 2, 2, "=AGGREGATE(15,5,A1:A4,2)");
    expect(cellValue(engine, sheetId, 2, 2)).toBe(4);
  });

  it("recalculates SUBTOTAL when range filters and color filters update visibility", () => {
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Keep");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Drop");
    engine.setCellInput(sheetId, 2, 1, "20");
    engine.setCellInput(sheetId, 3, 0, "Keep");
    engine.setCellInput(sheetId, 3, 1, "30");
    engine.setCellInput(sheetId, 0, 3, "=SUBTOTAL(9,B2:B4)");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(60);

    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 1 },
      },
      { 0: { type: "equals", value: "Keep" } },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });
    expect(cellValue(engine, sheetId, 0, 3)).toBe(40);

    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 1 },
      },
      { 0: { type: "color", target: "bgColor", color: "#34A853" } },
    )).toBe(true);
    expect(cellValue(engine, sheetId, 0, 3)).toBe(0);

    engine.formatCells(sheetId, [{ row: 1, col: 0 }], { bgColor: "#34A853" });
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true, 3: true });
    expect(cellValue(engine, sheetId, 0, 3)).toBe(10);

    expect(engine.clearRangeFilters(sheetId)).toBe(true);
    expect(cellValue(engine, sheetId, 0, 3)).toBe(60);
  });

  it("evaluates TODAY and NOW from the current clock and canonicalizes French aliases", () => {
    vi.useFakeTimers();
    vi.setSystemTime(new Date("2024-01-02T15:04:05Z"));

    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "=AUJOURDHUI()");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "=MAINTENANT()");

    const now = new Date();
    const expectedToday = buildDateSerial(
      now.getFullYear(),
      now.getMonth() + 1,
      now.getDate(),
    );
    const expectedNow = expectedToday + buildTimeSerial(
      now.getHours(),
      now.getMinutes(),
      now.getSeconds(),
    );

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("=TODAY()");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 1)?.input).toBe("=NOW()");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(expectedToday);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 1)).toBeCloseTo(expectedNow);
  });

  it("recalculates volatile functions when the clock changes", () => {
    vi.useFakeTimers();
    vi.setSystemTime(new Date("2024-01-02T12:00:00Z"));

    engine.setCellInput(sheetId, 0, 0, "=TODAY()");
    engine.setCellInput(sheetId, 0, 1, "=NOW()");

    const firstNow = cellValue(engine, sheetId, 0, 1);

    vi.setSystemTime(new Date("2024-01-04T01:02:03Z"));
    engine.setCellInput(sheetId, 1, 0, "1");

    const now = new Date();
    const expectedToday = buildDateSerial(
      now.getFullYear(),
      now.getMonth() + 1,
      now.getDate(),
    );
    const expectedNow = expectedToday + buildTimeSerial(
      now.getHours(),
      now.getMinutes(),
      now.getSeconds(),
    );

    expect(cellValue(engine, sheetId, 0, 0)).toBe(expectedToday);
    expect(cellValue(engine, sheetId, 0, 1)).toBeCloseTo(expectedNow);
    expect(cellValue(engine, sheetId, 0, 1)).not.toBe(firstNow);
  });

  it("recalculates RAND and RANDBETWEEN when volatile formulas rerun", () => {
    const randomValues = [0.11, 0.22, 0.33, 0.44, 0.55];
    vi.spyOn(Math, "random").mockImplementation(() => randomValues.shift() ?? 0);

    engine.setCellInput(sheetId, 0, 0, "=RAND()");
    engine.setCellInput(sheetId, 0, 1, "=RANDBETWEEN(1.2,3.8)");

    expect(cellValue(engine, sheetId, 0, 0)).toBeCloseTo(0.22);
    expect(cellValue(engine, sheetId, 0, 1)).toBe(2);

    engine.setCellInput(sheetId, 1, 0, "1");

    expect(cellValue(engine, sheetId, 0, 0)).toBeCloseTo(0.44);
    expect(cellValue(engine, sheetId, 0, 1)).toBe(3);
  });

  it("uses semicolon-separated formulas when the decimal separator is explicitly comma", () => {
    const localizedEngine = createEngine({
      locale: "en-US",
      decimalSeparator: ",",
    });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "=SUM(1,5;2)");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("=SUM(1.5,2)");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(3.5);
  });

  it("keeps comma-separated function arguments unambiguous", () => {
    engine.setCellInput(sheetId, 0, 0, "=SUM(1,2)");

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("=SUM(1,2)");
    expect(cellValue(engine, sheetId, 0, 0)).toBe(3);
  });

  it("canonicalizes localized French logical formulas on storage", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "=SI(VRAI; 1; 2)");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("=IF(TRUE, 1, 2)");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(1);
  });

  it("canonicalizes localized French boolean functions on storage", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "=VRAI()");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("=TRUE()");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(true);
  });

  it("evaluates localized scalar catch-up functions", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, '=SIERREUR(TROUVE("x";"abc");99)');
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "=DATE(2024;1;2)");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe('=IFERROR(FIND("x","abc"),99)');
    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(99);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 1)).toBe(45293);
  });

  it("evaluates Excel Unicode text character semantics end to end", () => {
    engine.setCellInput(sheetId, 0, 0, '=LEFT("😀x",1)');
    engine.setCellInput(sheetId, 0, 1, '=RIGHT("x😀",1)');
    engine.setCellInput(sheetId, 0, 2, '=MID("x😀y",2,1)');
    engine.setCellInput(sheetId, 1, 0, '=LEN("😀")');
    engine.setCellInput(sheetId, 1, 1, '=REPLACE("😀x",1,1,"Z")');
    engine.setCellInput(sheetId, 1, 2, '=FIND("y","x😀y")');
    engine.setCellInput(sheetId, 2, 0, '=SEARCH("y","x😀y")');

    expect(cellValue(engine, sheetId, 0, 0)).toBe("😀");
    expect(cellValue(engine, sheetId, 0, 1)).toBe("😀");
    expect(cellValue(engine, sheetId, 0, 2)).toBe("😀");
    expect(cellValue(engine, sheetId, 1, 0)).toBe(1);
    expect(cellValue(engine, sheetId, 1, 1)).toBe("Zx");
    expect(cellValue(engine, sheetId, 1, 2)).toBe(3);
    expect(cellValue(engine, sheetId, 2, 0)).toBe(3);
  });

  it("evaluates the next scalar date batch end to end", () => {
    engine.setCellInput(sheetId, 0, 0, "=EDATE(DATE(2024,1,31),1)");
    engine.setCellInput(sheetId, 0, 1, "=EOMONTH(DATE(2024,1,15),1)");
    engine.setCellInput(sheetId, 0, 2, '=DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"YM")');
    engine.setCellInput(sheetId, 1, 0, "=DAYS(DATE(2024,1,10),DATE(2024,1,1))");
    engine.setCellInput(sheetId, 1, 1, "=WEEKNUM(DATE(2021,1,1),21)");
    engine.setCellInput(sheetId, 1, 2, "=ISOWEEKNUM(DATE(2021,1,1))");

    expect(cellValue(engine, sheetId, 0, 0)).toBe(buildDateSerial(2024, 2, 29));
    expect(cellValue(engine, sheetId, 0, 1)).toBe(buildDateSerial(2024, 2, 29));
    expect(cellValue(engine, sheetId, 0, 2)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 0)).toBe(9);
    expect(cellValue(engine, sheetId, 1, 1)).toBe(53);
    expect(cellValue(engine, sheetId, 1, 2)).toBe(53);
  });

  it("canonicalizes and evaluates localized scalar date formulas", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "=MOIS.DECALER(DATE(2024;1;31);1)");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "=FIN.MOIS(DATE(2024;1;15);1)");
    localizedEngine.setCellInput(localizedSheetId, 0, 2, "=JOURS(DATE(2024;1;10);DATE(2024;1;1))");
    localizedEngine.setCellInput(localizedSheetId, 1, 0, "=NO.SEMAINE(DATE(2021;1;1);21)");
    localizedEngine.setCellInput(localizedSheetId, 1, 1, "=NO.SEMAINE.ISO(DATE(2021;1;1))");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("=EDATE(DATE(2024,1,31),1)");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 1)?.input).toBe("=EOMONTH(DATE(2024,1,15),1)");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 2)?.input).toBe("=DAYS(DATE(2024,1,10),DATE(2024,1,1))");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 0)?.input).toBe("=WEEKNUM(DATE(2021,1,1),21)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 1)?.input).toBe("=ISOWEEKNUM(DATE(2021,1,1))");

    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(buildDateSerial(2024, 2, 29));
    expect(cellValue(localizedEngine, localizedSheetId, 0, 1)).toBe(buildDateSerial(2024, 2, 29));
    expect(cellValue(localizedEngine, localizedSheetId, 0, 2)).toBe(9);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 0)).toBe(53);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 1)).toBe(53);
  });

  it("evaluates the business-date batch end to end", () => {
    engine.setCellInput(sheetId, 0, 1, "=DATE(2024,1,3)");
    engine.setCellInput(sheetId, 1, 1, "=DATE(2024,1,8)");
    engine.setCellInput(sheetId, 0, 2, "=WORKDAY(DATE(2024,1,1),5,B1:B2)");
    engine.setCellInput(sheetId, 1, 2, "=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,10),B1:B2)");
    engine.setCellInput(sheetId, 2, 2, "=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1)");

    expect(cellValue(engine, sheetId, 0, 2)).toBe(buildDateSerial(2024, 1, 10));
    expect(cellValue(engine, sheetId, 1, 2)).toBe(6);
    expect(cellValue(engine, sheetId, 2, 2)).toBeCloseTo(0.5765027322, 10);
  });

  it("canonicalizes and evaluates localized business-date formulas", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 1, "=DATE(2024;1;3)");
    localizedEngine.setCellInput(localizedSheetId, 1, 1, "=DATE(2024;1;8)");
    localizedEngine.setCellInput(localizedSheetId, 0, 2, "=SERIE.JOUR.OUVRE(DATE(2024;1;1);5;B1:B2)");
    localizedEngine.setCellInput(localizedSheetId, 1, 2, "=NB.JOURS.OUVRES(DATE(2024;1;1);DATE(2024;1;10);B1:B2)");
    localizedEngine.setCellInput(localizedSheetId, 2, 2, "=FRACTION.ANNEE(DATE(2012;1;1);DATE(2012;7;30);1)");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 2)?.input)
      .toBe("=WORKDAY(DATE(2024,1,1),5,B1:B2)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 2)?.input)
      .toBe("=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,10),B1:B2)");
    expect(localizedEngine.getCellData(localizedSheetId, 2, 2)?.input)
      .toBe("=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1)");

    expect(cellValue(localizedEngine, localizedSheetId, 0, 2)).toBe(buildDateSerial(2024, 1, 10));
    expect(cellValue(localizedEngine, localizedSheetId, 1, 2)).toBe(6);
    expect(cellValue(localizedEngine, localizedSheetId, 2, 2)).toBeCloseTo(0.5765027322, 10);
  });

  it("evaluates the next scalar date intl batch end to end", () => {
    engine.setCellInput(sheetId, 0, 1, "=DATE(2024,1,3)");
    engine.setCellInput(sheetId, 1, 1, "=DATE(2024,1,8)");
    engine.setCellInput(sheetId, 0, 2, "=DAYS360(DATE(2011,1,1),DATE(2011,12,31))");
    engine.setCellInput(sheetId, 1, 2, "=WORKDAY.INTL(DATE(2024,1,1),5,11,B1:B2)");
    engine.setCellInput(sheetId, 2, 2, '=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,10),"0000011",B1:B2)');
    engine.setCellInput(sheetId, 3, 2, "=EPOCHTODATE(0,2)");

    expect(cellValue(engine, sheetId, 0, 2)).toBe(360);
    expect(cellValue(engine, sheetId, 1, 2)).toBe(buildDateSerial(2024, 1, 9));
    expect(cellValue(engine, sheetId, 2, 2)).toBe(6);
    expect(cellValue(engine, sheetId, 3, 2)).toBe(buildDateSerial(1970, 1, 1));
  });

  it("canonicalizes and evaluates localized scalar date intl formulas", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 1, "=DATE(2024;1;3)");
    localizedEngine.setCellInput(localizedSheetId, 1, 1, "=DATE(2024;1;8)");
    localizedEngine.setCellInput(localizedSheetId, 0, 2, "=JOURS360(DATE(2011;1;1);DATE(2011;12;31))");
    localizedEngine.setCellInput(localizedSheetId, 1, 2, "=SERIE.JOUR.OUVRE.INTL(DATE(2024;1;1);5;11;B1:B2)");
    localizedEngine.setCellInput(localizedSheetId, 2, 2, '=NB.JOURS.OUVRES.INTL(DATE(2024;1;1);DATE(2024;1;10);"0000011";B1:B2)');
    localizedEngine.setCellInput(localizedSheetId, 3, 2, "=EPOCHTODATE(0;2)");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 2)?.input)
      .toBe("=DAYS360(DATE(2011,1,1),DATE(2011,12,31))");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 2)?.input)
      .toBe("=WORKDAY.INTL(DATE(2024,1,1),5,11,B1:B2)");
    expect(localizedEngine.getCellData(localizedSheetId, 2, 2)?.input)
      .toBe('=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,10),"0000011",B1:B2)');
    expect(localizedEngine.getCellData(localizedSheetId, 3, 2)?.input)
      .toBe("=EPOCHTODATE(0,2)");

    expect(cellValue(localizedEngine, localizedSheetId, 0, 2)).toBe(360);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 2)).toBe(buildDateSerial(2024, 1, 9));
    expect(cellValue(localizedEngine, localizedSheetId, 2, 2)).toBe(6);
    expect(cellValue(localizedEngine, localizedSheetId, 3, 2)).toBe(buildDateSerial(1970, 1, 1));
  });

  it("evaluates the next scalar formula batch end to end", () => {
    engine.setCellInput(sheetId, 0, 0, "=IFS(FALSE,1,TRUE,2)");
    engine.setCellInput(sheetId, 0, 1, '=SWITCH("b","a",1,"b",2,0)');
    engine.setCellInput(sheetId, 0, 2, "=XOR(TRUE,FALSE,TRUE)");
    engine.setCellInput(sheetId, 1, 0, '=CHAR(65)&T("!")');
    engine.setCellInput(sheetId, 1, 1, '=CODE("A")+N(TRUE)+N("7")');

    expect(cellValue(engine, sheetId, 0, 0)).toBe(2);
    expect(cellValue(engine, sheetId, 0, 1)).toBe(2);
    expect(cellValue(engine, sheetId, 0, 2)).toBe(false);
    expect(cellValue(engine, sheetId, 1, 0)).toBe("A!");
    expect(cellValue(engine, sheetId, 1, 1)).toBe(66);
  });

  it("concatenates range inputs into a single scalar cell without spilling", () => {
    engine.setCellInput(sheetId, 0, 0, "a1");
    engine.setCellInput(sheetId, 0, 1, "b1");
    engine.setCellInput(sheetId, 1, 0, "a2");
    engine.setCellInput(sheetId, 1, 1, "b2");
    engine.setCellInput(sheetId, 0, 3, '=CONCAT(A1:B2,"!")');

    expect(cellValue(engine, sheetId, 0, 3)).toBe("a1b1a2b2!");
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toBeUndefined();

    engine.setCellInput(sheetId, 1, 1, "B2");

    expect(cellValue(engine, sheetId, 0, 3)).toBe("a1b1a2B2!");
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toBeUndefined();
  });

  it("evaluates the next scalar math batch end to end", () => {
    engine.setCellInput(sheetId, 0, 0, "=PI()");
    engine.setCellInput(sheetId, 0, 1, "=SQRT(81)");
    engine.setCellInput(sheetId, 0, 2, "=SIGN(-42)");
    engine.setCellInput(sheetId, 1, 0, "=EXP(1)");
    engine.setCellInput(sheetId, 1, 1, "=LOG(8,2)+LOG10(1000)");
    engine.setCellInput(sheetId, 1, 2, "=DEGREES(PI())+LN(EXP(2))");
    engine.setCellInput(sheetId, 2, 0, "=RADIANS(180)");

    expect(cellValue(engine, sheetId, 0, 0)).toBeCloseTo(Math.PI);
    expect(cellValue(engine, sheetId, 0, 1)).toBe(9);
    expect(cellValue(engine, sheetId, 0, 2)).toBe(-1);
    expect(cellValue(engine, sheetId, 1, 0)).toBeCloseTo(Math.E);
    expect(cellValue(engine, sheetId, 1, 1)).toBeCloseTo(6);
    expect(cellValue(engine, sheetId, 1, 2)).toBeCloseTo(182);
    expect(cellValue(engine, sheetId, 2, 0)).toBeCloseTo(Math.PI);
  });

  it("canonicalizes and evaluates localized scalar math formulas", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "=RACINE(81)");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "=SIGNE(-5)");
    localizedEngine.setCellInput(localizedSheetId, 0, 2, "=DEGRES(PI())");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("=SQRT(81)");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 1)?.input).toBe("=SIGN(-5)");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 2)?.input).toBe("=DEGREES(PI())");

    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(9);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 1)).toBe(-1);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 2)).toBeCloseTo(180);
  });

  it("evaluates the next scalar trig batch end to end", () => {
    engine.setCellInput(sheetId, 0, 0, "=COS(PI())");
    engine.setCellInput(sheetId, 0, 1, "=SIN(PI()/2)");
    engine.setCellInput(sheetId, 0, 2, "=TAN(PI()/4)");
    engine.setCellInput(sheetId, 1, 0, "=ACOS(-0.5)");
    engine.setCellInput(sheetId, 1, 1, "=ASIN(0.5)");
    engine.setCellInput(sheetId, 1, 2, "=ATAN2(-1,-1)");
    engine.setCellInput(sheetId, 2, 0, "=COSH(4)");
    engine.setCellInput(sheetId, 2, 1, "=SINH(-2)");
    engine.setCellInput(sheetId, 2, 2, "=TANH(0.5)");
    engine.setCellInput(sheetId, 3, 0, "=ACOSH(2)");
    engine.setCellInput(sheetId, 3, 1, "=ASINH(-2)");
    engine.setCellInput(sheetId, 3, 2, "=ATANH(0.5)");

    expect(cellValue(engine, sheetId, 0, 0)).toBeCloseTo(-1);
    expect(cellValue(engine, sheetId, 0, 1)).toBeCloseTo(1);
    expect(cellValue(engine, sheetId, 0, 2)).toBeCloseTo(1);
    expect(cellValue(engine, sheetId, 1, 0)).toBeCloseTo((2 * Math.PI) / 3);
    expect(cellValue(engine, sheetId, 1, 1)).toBeCloseTo(Math.PI / 6);
    expect(cellValue(engine, sheetId, 1, 2)).toBeCloseTo((-3 * Math.PI) / 4);
    expect(cellValue(engine, sheetId, 2, 0)).toBeCloseTo(Math.cosh(4));
    expect(cellValue(engine, sheetId, 2, 1)).toBeCloseTo(Math.sinh(-2));
    expect(cellValue(engine, sheetId, 2, 2)).toBeCloseTo(Math.tanh(0.5));
    expect(cellValue(engine, sheetId, 3, 0)).toBeCloseTo(Math.acosh(2));
    expect(cellValue(engine, sheetId, 3, 1)).toBeCloseTo(Math.asinh(-2));
    expect(cellValue(engine, sheetId, 3, 2)).toBeCloseTo(Math.atanh(0.5));
  });

  it("canonicalizes and evaluates localized scalar trig formulas", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "=COS(PI())");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "=SIN(PI()/2)");
    localizedEngine.setCellInput(localizedSheetId, 0, 2, "=ATAN2(-1;-1)");
    localizedEngine.setCellInput(localizedSheetId, 1, 0, "=TANH(0,5)");
    localizedEngine.setCellInput(localizedSheetId, 1, 1, "=ACOSH(2)");
    localizedEngine.setCellInput(localizedSheetId, 1, 2, "=ATANH(0,5)");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("=COS(PI())");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 1)?.input).toBe("=SIN(PI()/2)");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 2)?.input).toBe("=ATAN2(-1,-1)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 0)?.input).toBe("=TANH(0.5)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 1)?.input).toBe("=ACOSH(2)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 2)?.input).toBe("=ATANH(0.5)");

    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBeCloseTo(-1);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 1)).toBeCloseTo(1);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 2)).toBeCloseTo((-3 * Math.PI) / 4);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 0)).toBeCloseTo(Math.tanh(0.5));
    expect(cellValue(localizedEngine, localizedSheetId, 1, 1)).toBeCloseTo(Math.acosh(2));
    expect(cellValue(localizedEngine, localizedSheetId, 1, 2)).toBeCloseTo(Math.atanh(0.5));
  });

  it("evaluates the next scalar reciprocal trig batch end to end", () => {
    engine.setCellInput(sheetId, 0, 0, "=ACOT(2)");
    engine.setCellInput(sheetId, 0, 1, "=COT(PI()/4)");
    engine.setCellInput(sheetId, 0, 2, "=CSC(PI()/2)");
    engine.setCellInput(sheetId, 1, 0, "=SEC(PI()/3)");
    engine.setCellInput(sheetId, 1, 1, "=ACOTH(2)");
    engine.setCellInput(sheetId, 1, 2, "=COTH(2)");
    engine.setCellInput(sheetId, 2, 0, "=CSCH(1.5)");
    engine.setCellInput(sheetId, 2, 1, "=SECH(1.5)");
    engine.setCellInput(sheetId, 2, 2, "=SQRTPI(9)");
    engine.setCellInput(sheetId, 3, 0, "=COTH(134217728)");
    engine.setCellInput(sheetId, 3, 1, "=CSCH(134217728)");
    engine.setCellInput(sheetId, 3, 2, "=SECH(134217728)");

    expect(cellValue(engine, sheetId, 0, 0)).toBeCloseTo(Math.atan2(1, 2));
    expect(cellValue(engine, sheetId, 0, 1)).toBeCloseTo(1);
    expect(cellValue(engine, sheetId, 0, 2)).toBeCloseTo(1);
    expect(cellValue(engine, sheetId, 1, 0)).toBeCloseTo(2);
    expect(cellValue(engine, sheetId, 1, 1)).toBeCloseTo(Math.atanh(0.5));
    expect(cellValue(engine, sheetId, 1, 2)).toBeCloseTo(1 / Math.tanh(2));
    expect(cellValue(engine, sheetId, 2, 0)).toBeCloseTo(1 / Math.sinh(1.5));
    expect(cellValue(engine, sheetId, 2, 1)).toBeCloseTo(1 / Math.cosh(1.5));
    expect(cellValue(engine, sheetId, 2, 2)).toBeCloseTo(Math.sqrt(9 * Math.PI));
    expect(engine.getCellData(sheetId, 3, 0)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 0)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(engine.getCellData(sheetId, 3, 1)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 1)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(engine.getCellData(sheetId, 3, 2)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 2)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
  });

  it("canonicalizes and evaluates localized scalar reciprocal trig formulas", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "=ACOT(2)");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "=COT(PI()/4)");
    localizedEngine.setCellInput(localizedSheetId, 0, 2, "=SEC(PI()/3)");
    localizedEngine.setCellInput(localizedSheetId, 1, 0, "=ACOTH(2)");
    localizedEngine.setCellInput(localizedSheetId, 1, 1, "=COTH(0,5)");
    localizedEngine.setCellInput(localizedSheetId, 1, 2, "=CSCH(1,5)");
    localizedEngine.setCellInput(localizedSheetId, 2, 0, "=SECH(1,5)");
    localizedEngine.setCellInput(localizedSheetId, 2, 1, "=SQRTPI(9)");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("=ACOT(2)");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 1)?.input).toBe("=COT(PI()/4)");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 2)?.input).toBe("=SEC(PI()/3)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 0)?.input).toBe("=ACOTH(2)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 1)?.input).toBe("=COTH(0.5)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 2)?.input).toBe("=CSCH(1.5)");
    expect(localizedEngine.getCellData(localizedSheetId, 2, 0)?.input).toBe("=SECH(1.5)");
    expect(localizedEngine.getCellData(localizedSheetId, 2, 1)?.input).toBe("=SQRTPI(9)");

    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBeCloseTo(Math.atan2(1, 2));
    expect(cellValue(localizedEngine, localizedSheetId, 0, 1)).toBeCloseTo(1);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 2)).toBeCloseTo(2);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 0)).toBeCloseTo(Math.atanh(0.5));
    expect(cellValue(localizedEngine, localizedSheetId, 1, 1)).toBeCloseTo(1 / Math.tanh(0.5));
    expect(cellValue(localizedEngine, localizedSheetId, 1, 2)).toBeCloseTo(1 / Math.sinh(1.5));
    expect(cellValue(localizedEngine, localizedSheetId, 2, 0)).toBeCloseTo(1 / Math.cosh(1.5));
    expect(cellValue(localizedEngine, localizedSheetId, 2, 1)).toBeCloseTo(Math.sqrt(9 * Math.PI));
  });

  it("evaluates the next scalar rounding/parity batch end to end", () => {
    engine.setCellInput(sheetId, 0, 0, "=ROUNDUP(3.14159,3)");
    engine.setCellInput(sheetId, 0, 1, "=ROUNDDOWN(-3.14159,1)");
    engine.setCellInput(sheetId, 0, 2, "=TRUNC(31415.92654,-2)");
    engine.setCellInput(sheetId, 1, 0, "=QUOTIENT(-10,3)");
    engine.setCellInput(sheetId, 1, 1, "=EVEN(1.5)+ODD(-2)");
    engine.setCellInput(sheetId, 1, 2, "=ISEVEN(2.5)");
    engine.setCellInput(sheetId, 2, 0, "=ISODD(-1)");

    expect(cellValue(engine, sheetId, 0, 0)).toBe(3.142);
    expect(cellValue(engine, sheetId, 0, 1)).toBe(-3.1);
    expect(cellValue(engine, sheetId, 0, 2)).toBe(31400);
    expect(cellValue(engine, sheetId, 1, 0)).toBe(-3);
    expect(cellValue(engine, sheetId, 1, 1)).toBe(-1);
    expect(cellValue(engine, sheetId, 1, 2)).toBe(true);
    expect(cellValue(engine, sheetId, 2, 0)).toBe(true);
  });

  it("canonicalizes and evaluates localized scalar rounding/parity formulas", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "=ARRONDI.SUP(3,14159;3)");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "=ARRONDI.INF(-3,14159;1)");
    localizedEngine.setCellInput(localizedSheetId, 0, 2, "=TRONQUE(31415,92654;-2)");
    localizedEngine.setCellInput(localizedSheetId, 1, 0, "=PAIR(1,5)");
    localizedEngine.setCellInput(localizedSheetId, 1, 1, "=IMPAIR(-2)");
    localizedEngine.setCellInput(localizedSheetId, 1, 2, "=EST.PAIR(2,5)");
    localizedEngine.setCellInput(localizedSheetId, 2, 0, "=EST.IMPAIR(-1)");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("=ROUNDUP(3.14159,3)");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 1)?.input).toBe("=ROUNDDOWN(-3.14159,1)");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 2)?.input).toBe("=TRUNC(31415.92654,-2)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 0)?.input).toBe("=EVEN(1.5)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 1)?.input).toBe("=ODD(-2)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 2)?.input).toBe("=ISEVEN(2.5)");
    expect(localizedEngine.getCellData(localizedSheetId, 2, 0)?.input).toBe("=ISODD(-1)");

    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(3.142);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 1)).toBe(-3.1);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 2)).toBe(31400);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 0)).toBe(2);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 1)).toBe(-3);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 2)).toBe(true);
    expect(cellValue(localizedEngine, localizedSheetId, 2, 0)).toBe(true);
  });

  it("evaluates the next scalar significance and combinatorics batch end to end", () => {
    engine.setCellInput(sheetId, 0, 0, "=CEILING(2.5,2)");
    engine.setCellInput(sheetId, 0, 1, "=FLOOR(2.5,2)");
    engine.setCellInput(sheetId, 0, 2, "=MROUND(1.3,0.2)");
    engine.setCellInput(sheetId, 1, 0, "=CEILING.MATH(-5.5,2,-1)");
    engine.setCellInput(sheetId, 1, 1, "=FLOOR.MATH(-5.5,2,-1)");
    engine.setCellInput(sheetId, 1, 2, "=CEILING.PRECISE(-4.3,-2)");
    engine.setCellInput(sheetId, 2, 0, "=FLOOR.PRECISE(-3.2,1)");
    engine.setCellInput(sheetId, 2, 1, "=ISO.CEILING(-4.3,2)");
    engine.setCellInput(sheetId, 2, 2, "=FACT(5)+FACTDOUBLE(6)");
    engine.setCellInput(sheetId, 3, 0, "=COMBIN(8,2)");
    engine.setCellInput(sheetId, 3, 1, "=COMBINA(4,3)");
    engine.setCellInput(sheetId, 3, 2, "=FLOOR(-2.5,2)");

    expect(cellValue(engine, sheetId, 0, 0)).toBe(4);
    expect(cellValue(engine, sheetId, 0, 1)).toBe(2);
    expect(cellValue(engine, sheetId, 0, 2)).toBeCloseTo(1.4);
    expect(cellValue(engine, sheetId, 1, 0)).toBe(-6);
    expect(cellValue(engine, sheetId, 1, 1)).toBe(-4);
    expect(cellValue(engine, sheetId, 1, 2)).toBe(-4);
    expect(cellValue(engine, sheetId, 2, 0)).toBe(-4);
    expect(cellValue(engine, sheetId, 2, 1)).toBe(-4);
    expect(cellValue(engine, sheetId, 2, 2)).toBe(168);
    expect(cellValue(engine, sheetId, 3, 0)).toBe(28);
    expect(cellValue(engine, sheetId, 3, 1)).toBe(20);
    expect(cellValue(engine, sheetId, 3, 2)).toBe(-4);
  });

  it("canonicalizes and evaluates localized scalar significance formulas", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "=PLAFOND(2,5;2)");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "=PLANCHER(2,5;2)");
    localizedEngine.setCellInput(localizedSheetId, 0, 2, "=ARRONDI.AU.MULTIPLE(1,3;0,2)");
    localizedEngine.setCellInput(localizedSheetId, 1, 0, "=PLAFOND.MATH(-5,5;2;-1)");
    localizedEngine.setCellInput(localizedSheetId, 1, 1, "=PLANCHER.MATH(-5,5;2;-1)");
    localizedEngine.setCellInput(localizedSheetId, 1, 2, "=PLAFOND.PRECIS(-4,3;-2)");
    localizedEngine.setCellInput(localizedSheetId, 2, 0, "=PLANCHER.PRECIS(-3,2;1)");
    localizedEngine.setCellInput(localizedSheetId, 2, 1, "=ISO.PLAFOND(-4,3;2)");
    localizedEngine.setCellInput(localizedSheetId, 2, 2, "=FACTDOUBLE(7)");
    localizedEngine.setCellInput(localizedSheetId, 3, 0, "=COMBIN(8;2)");
    localizedEngine.setCellInput(localizedSheetId, 3, 1, "=COMBINA(4;3)");

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input).toBe("=CEILING(2.5,2)");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 1)?.input).toBe("=FLOOR(2.5,2)");
    expect(localizedEngine.getCellData(localizedSheetId, 0, 2)?.input).toBe("=MROUND(1.3,0.2)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 0)?.input).toBe("=CEILING.MATH(-5.5,2,-1)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 1)?.input).toBe("=FLOOR.MATH(-5.5,2,-1)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 2)?.input).toBe("=CEILING.PRECISE(-4.3,-2)");
    expect(localizedEngine.getCellData(localizedSheetId, 2, 0)?.input).toBe("=FLOOR.PRECISE(-3.2,1)");
    expect(localizedEngine.getCellData(localizedSheetId, 2, 1)?.input).toBe("=ISO.CEILING(-4.3,2)");

    expect(cellValue(localizedEngine, localizedSheetId, 0, 0)).toBe(4);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 1)).toBe(2);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 2)).toBeCloseTo(1.4);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 0)).toBe(-6);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 1)).toBe(-4);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 2)).toBe(-4);
    expect(cellValue(localizedEngine, localizedSheetId, 2, 0)).toBe(-4);
    expect(cellValue(localizedEngine, localizedSheetId, 2, 1)).toBe(-4);
    expect(cellValue(localizedEngine, localizedSheetId, 2, 2)).toBe(105);
    expect(cellValue(localizedEngine, localizedSheetId, 3, 0)).toBe(28);
    expect(cellValue(localizedEngine, localizedSheetId, 3, 1)).toBe(20);
  });

  it("evaluates the next scalar integer and series batch end to end", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "-0.5");
    engine.setCellInput(sheetId, 2, 0, "0.041666666666666664");
    engine.setCellInput(sheetId, 3, 0, "-0.001388888888888889");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 1, 1, "skip");
    engine.setCellInput(sheetId, 2, 1, "TRUE");
    engine.setCellInput(sheetId, 3, 1, "=NA()");

    engine.setCellInput(sheetId, 0, 2, "=GCD(24,36,54)");
    engine.setCellInput(sheetId, 1, 2, "=LCM(5,6,15)");
    engine.setCellInput(sheetId, 2, 2, "=MULTINOMIAL(2,3,4)");
    engine.setCellInput(sheetId, 3, 2, "=SERIESSUM(PI()/4,0,2,A1:A4)");
    engine.setCellInput(sheetId, 4, 2, '=SUMSQ(3,"4",B1:B4)');
    engine.setCellInput(
      sheetId,
      5,
      2,
      "=SERIESSUM(PI()/4,0,2,{1,-0.5,0.041666666666666664,-0.001388888888888889})",
    );

    expect(cellValue(engine, sheetId, 0, 2)).toBe(6);
    expect(cellValue(engine, sheetId, 1, 2)).toBe(30);
    expect(cellValue(engine, sheetId, 2, 2)).toBe(1260);
    expect(cellValue(engine, sheetId, 3, 2)).toBeCloseTo(0.7071032148228457);
    expect(cellValue(engine, sheetId, 4, 2)).toBe(29);
    expect(cellValue(engine, sheetId, 5, 2)).toBeCloseTo(0.7071032148228457);
  });

  it("canonicalizes and evaluates localized scalar integer and series formulas", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "1");
    localizedEngine.setCellInput(localizedSheetId, 1, 0, "-0,5");
    localizedEngine.setCellInput(localizedSheetId, 2, 0, "0,041666666666666664");
    localizedEngine.setCellInput(localizedSheetId, 3, 0, "-0,001388888888888889");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "2");
    localizedEngine.setCellInput(localizedSheetId, 1, 1, "skip");
    localizedEngine.setCellInput(localizedSheetId, 2, 1, "VRAI");
    localizedEngine.setCellInput(localizedSheetId, 3, 1, "=NA()");

    localizedEngine.setCellInput(localizedSheetId, 0, 2, "=PGCD(24;36;54)");
    localizedEngine.setCellInput(localizedSheetId, 1, 2, "=PPCM(5;6;15)");
    localizedEngine.setCellInput(localizedSheetId, 2, 2, "=MULTINOMIALE(2;3;4)");
    localizedEngine.setCellInput(localizedSheetId, 3, 2, "=SOMME.SERIES(PI()/4;0;2;A1:A4)");
    localizedEngine.setCellInput(localizedSheetId, 4, 2, '=SOMME.CARRES(3;"4";B1:B4)');

    expect(localizedEngine.getCellData(localizedSheetId, 0, 2)?.input).toBe("=GCD(24,36,54)");
    expect(localizedEngine.getCellData(localizedSheetId, 1, 2)?.input).toBe("=LCM(5,6,15)");
    expect(localizedEngine.getCellData(localizedSheetId, 2, 2)?.input).toBe("=MULTINOMIAL(2,3,4)");
    expect(localizedEngine.getCellData(localizedSheetId, 3, 2)?.input).toBe("=SERIESSUM(PI()/4,0,2,A1:A4)");
    expect(localizedEngine.getCellData(localizedSheetId, 4, 2)?.input).toBe('=SUMSQ(3,"4",B1:B4)');

    expect(cellValue(localizedEngine, localizedSheetId, 0, 2)).toBe(6);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 2)).toBe(30);
    expect(cellValue(localizedEngine, localizedSheetId, 2, 2)).toBe(1260);
    expect(cellValue(localizedEngine, localizedSheetId, 3, 2)).toBeCloseTo(0.7071032148228457);
    expect(cellValue(localizedEngine, localizedSheetId, 4, 2)).toBe(29);
  });

  it("evaluates the next lookup/reference batch end to end", () => {
    engine.setCellInput(sheetId, 1, 0, "apples");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "bananas");
    engine.setCellInput(sheetId, 2, 1, "20");
    engine.setCellInput(sheetId, 3, 0, "carrots");
    engine.setCellInput(sheetId, 3, 1, "30");
    engine.setCellInput(sheetId, 5, 0, "Q1");
    engine.setCellInput(sheetId, 5, 1, "Q2");
    engine.setCellInput(sheetId, 5, 2, "Q3");
    engine.setCellInput(sheetId, 6, 0, "100");
    engine.setCellInput(sheetId, 6, 1, "125");
    engine.setCellInput(sheetId, 6, 2, "150");

    engine.setCellInput(sheetId, 1, 3, '=VLOOKUP("bananas",A2:B4,2,FALSE)');
    engine.setCellInput(sheetId, 2, 3, '=INDEX(B2:B4,MATCH("carrots",A2:A4,0))');
    engine.setCellInput(sheetId, 3, 3, "=CHOOSE(2,ROWS(A2:A4),COLUMNS(A2:B4),99)");
    engine.setCellInput(sheetId, 4, 3, "=ROW()+COLUMN()");
    engine.setCellInput(sheetId, 5, 3, '=HLOOKUP("Q2",A6:C7,2,FALSE)');

    expect(cellValue(engine, sheetId, 1, 3)).toBe(20);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(30);
    expect(cellValue(engine, sheetId, 3, 3)).toBe(2);
    expect(cellValue(engine, sheetId, 4, 3)).toBe(9);
    expect(cellValue(engine, sheetId, 5, 3)).toBe(125);
  });

  it("evaluates the next xlookup/xmatch batch end to end", () => {
    engine.setCellInput(sheetId, 0, 0, "apples");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 1, 0, "bananas");
    engine.setCellInput(sheetId, 1, 1, "20");
    engine.setCellInput(sheetId, 2, 0, "bananas");
    engine.setCellInput(sheetId, 2, 1, "25");
    engine.setCellInput(sheetId, 3, 0, "carrots");
    engine.setCellInput(sheetId, 3, 1, "30");
    engine.setCellInput(sheetId, 5, 0, "1");
    engine.setCellInput(sheetId, 5, 1, "3");
    engine.setCellInput(sheetId, 5, 2, "5");
    engine.setCellInput(sheetId, 5, 3, "9");
    engine.setCellInput(sheetId, 7, 0, "100");
    engine.setCellInput(sheetId, 7, 1, "125");
    engine.setCellInput(sheetId, 7, 2, "150");
    engine.setCellInput(sheetId, 7, 3, "175");

    engine.setCellInput(sheetId, 0, 3, '=XMATCH("bananas",A1:A4,0,-1)');
    engine.setCellInput(sheetId, 1, 3, '=XLOOKUP("bananas",A1:A4,B1:B4,"missing",0,-1)');
    engine.setCellInput(sheetId, 2, 3, '=XLOOKUP(6,A6:D6,A8:D8,"missing",-1)');
    engine.setCellInput(sheetId, 3, 3, '=XLOOKUP("pears",A1:A4,B1:B4,"missing")');

    expect(cellValue(engine, sheetId, 0, 3)).toBe(3);
    expect(cellValue(engine, sheetId, 1, 3)).toBe(25);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(150);
    expect(cellValue(engine, sheetId, 3, 3)).toBe("missing");
  });

  it("canonicalizes and evaluates localized lookup/reference formulas", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "apples");
    localizedEngine.setCellInput(localizedSheetId, 1, 0, "bananas");
    localizedEngine.setCellInput(localizedSheetId, 2, 0, "carrots");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "10");
    localizedEngine.setCellInput(localizedSheetId, 1, 1, "20");
    localizedEngine.setCellInput(localizedSheetId, 2, 1, "30");

    localizedEngine.setCellInput(localizedSheetId, 0, 3, '=RECHERCHEV("ban*";A1:B3;2;FAUX)');
    localizedEngine.setCellInput(localizedSheetId, 1, 3, '=RECHERCHEX("ban*";A1:A3;B1:B3;"raté";2)');
    localizedEngine.setCellInput(localizedSheetId, 2, 3, '=EQUIVX("ban*";A1:A3;2)');
    localizedEngine.setCellInput(localizedSheetId, 3, 3, '=LIGNE()+COLONNE()');

    expect(localizedEngine.getCellData(localizedSheetId, 0, 3)?.input).toBe('=VLOOKUP("ban*",A1:B3,2,FALSE)');
    expect(localizedEngine.getCellData(localizedSheetId, 1, 3)?.input).toBe('=XLOOKUP("ban*",A1:A3,B1:B3,"raté",2)');
    expect(localizedEngine.getCellData(localizedSheetId, 2, 3)?.input).toBe('=XMATCH("ban*",A1:A3,2)');
    expect(localizedEngine.getCellData(localizedSheetId, 3, 3)?.input).toBe("=ROW()+COLUMN()");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 3)).toBe(20);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 3)).toBe(20);
    expect(cellValue(localizedEngine, localizedSheetId, 2, 3)).toBe(2);
    expect(cellValue(localizedEngine, localizedSheetId, 3, 3)).toBe(8);
  });

  it("evaluates #N/A-aware functions and no-match branches end to end", () => {
    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(localizedSheetId, 0, 0, "=NA()");
    localizedEngine.setCellInput(localizedSheetId, 0, 1, "=ESTNA(A1)");
    localizedEngine.setCellInput(localizedSheetId, 0, 2, "=ESTERR(A1)");
    localizedEngine.setCellInput(localizedSheetId, 1, 0, "=SI.NON.DISP(A1;99)");
    localizedEngine.setCellInput(localizedSheetId, 1, 1, "=IFS(FALSE;1)");
    localizedEngine.setCellInput(localizedSheetId, 1, 2, '=SWITCH("x";"a";1;"b";2)');

    expect(localizedEngine.getCellData(localizedSheetId, 1, 0)?.input).toBe("=IFNA(A1,99)");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 1)).toBe(true);
    expect(cellValue(localizedEngine, localizedSheetId, 0, 2)).toBe(false);
    expect(cellValue(localizedEngine, localizedSheetId, 1, 0)).toBe(99);

    let value = cellValue(localizedEngine, localizedSheetId, 0, 0);
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.NA);

    value = cellValue(localizedEngine, localizedSheetId, 1, 1);
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.NA);

    value = cellValue(localizedEngine, localizedSheetId, 1, 2);
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.NA);
  });

  it("evaluates date parts and updated COUNT semantics in formulas", () => {
    engine.setCellInput(sheetId, 0, 0, "1/2/2024");
    engine.setCellInput(sheetId, 1, 0, '="7"');
    engine.setCellInput(sheetId, 2, 0, "9");
    engine.setCellInput(sheetId, 3, 0, "=NA()");
    engine.setCellInput(sheetId, 0, 1, "=YEAR(A1)+MONTH(A1)+DAY(A1)");
    engine.setCellInput(sheetId, 1, 1, '=COUNT(NA(),NOT(FALSE),"1"&"2",A2:A4)');

    expect(cellValue(engine, sheetId, 0, 1)).toBe(2027);
    expect(cellValue(engine, sheetId, 1, 1)).toBe(3);
  });

  it("evaluates CONFIDENCE.T end to end, including truncation and localized names", () => {
    engine.setCellInput(sheetId, 0, 0, "=CONFIDENCE.T(0.05,1,50)");
    engine.setCellInput(sheetId, 1, 0, "=CONFIDENCE.T(0.05,1,1.9)");

    expect(cellValue(engine, sheetId, 0, 0)).toBeCloseTo(0.284196855, 9);

    let value = engine.getCellData(sheetId, 1, 0)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.DIV0);

    const localizedEngine = createEngine({ locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);

    localizedEngine.setCellInput(
      localizedSheetId,
      0,
      0,
      "=INTERVALLE.CONFIANCE.STUDENT(0,05;1;50,9)",
    );

    expect(localizedEngine.getCellData(localizedSheetId, 0, 0)?.input)
      .toBe("=CONFIDENCE.T(0.05,1,50.9)");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 0))
      .toBeCloseTo(0.284196855, 9);
  });

  it("evaluates the FORECAST.ETS family end to end on the Excel sample series", () => {
    engine = createEngine({ rows: 100, cols: 12 });
    sheetId = firstSheetId(engine);

    for (const [index, value] of forecastEtsSampleValues.entries()) {
      engine.setCellInput(sheetId, index, 0, String(index + 1));
      engine.setCellInput(sheetId, index, 1, String(value));
    }

    engine.setCellInput(sheetId, 0, 3, "=FORECAST.ETS(6,{2;4;6;8;10},{1;2;3;4;5},0)");
    engine.setCellInput(sheetId, 1, 3, "=FORECAST.ETS.CONFINT(6,{2;4;6;8;10},{1;2;3;4;5},0.95,0)");
    engine.setCellInput(sheetId, 2, 3, "=FORECAST.ETS.SEASONALITY(B1:B57,A1:A57)");
    engine.setCellInput(sheetId, 3, 3, "=FORECAST.ETS.STAT(B1:B57,A1:A57,8)");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(12);
    expect(cellValue(engine, sheetId, 1, 3)).toBe(0);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(12);
    expect(cellValue(engine, sheetId, 3, 3)).toBe(1);

    const localizedEngine = createEngine({ rows: 100, cols: 12, locale: "fr-FR" });
    const localizedSheetId = firstSheetId(localizedEngine);
    for (const [index, value] of forecastEtsSampleValues.entries()) {
      localizedEngine.setCellInput(localizedSheetId, index, 0, String(index + 1));
      localizedEngine.setCellInput(localizedSheetId, index, 1, String(value));
    }

    localizedEngine.setCellInput(
      localizedSheetId,
      0,
      4,
      "=PREVISION.ETS.CARACTERESAISONNIER(B1:B57;A1:A57;1;0)",
    );

    expect(localizedEngine.getCellData(localizedSheetId, 0, 4)?.input)
      .toBe("=FORECAST.ETS.SEASONALITY(B1:B57,A1:A57,1,0)");
    expect(cellValue(localizedEngine, localizedSheetId, 0, 4)).toBe(12);
  });

  it("matches the promoted conformity edge cases end to end", () => {
    engine.setCellInput(sheetId, 0, 0, "42");
    engine.setCellInput(sheetId, 0, 1, '=INDIRECT("R1C1",FALSE)');
    engine.setCellInput(sheetId, 0, 2, "=IFERROR(1/0,A2)");
    engine.setCellInput(sheetId, 0, 3, "=TIME(32768,0,0)");
    engine.setCellInput(sheetId, 0, 4, '=ISEVEN("2")');
    engine.setCellInput(sheetId, 0, 5, "=ISEVEN(TRUE)");
    engine.setCellInput(sheetId, 0, 6, '=ISODD("3")');
    engine.setCellInput(sheetId, 0, 7, "=POWER(-1,0.5)");
    engine.setCellInput(sheetId, 0, 8, "=POWER(10,400)");
    engine.setCellInput(sheetId, 2, 1, '=TEXTSPLIT("A-b","a","|",0,1)');

    expect(cellValue(engine, sheetId, 0, 1)).toBe(42);
    expect(cellValue(engine, sheetId, 0, 2)).toBe("");

    let value = engine.getCellData(sheetId, 0, 3)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.NUM);

    value = engine.getCellData(sheetId, 0, 4)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.VALUE);

    value = engine.getCellData(sheetId, 0, 5)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.VALUE);

    value = engine.getCellData(sheetId, 0, 6)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.VALUE);

    value = engine.getCellData(sheetId, 0, 7)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.NUM);

    value = engine.getCellData(sheetId, 0, 8)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.NUM);

    expect(cellValue(engine, sheetId, 2, 1)).toBe("");
    expect(cellValue(engine, sheetId, 2, 2)).toBe("-b");
    expect(engine.getCellData(sheetId, 2, 1)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 1,
    });
    expect(engine.getCellData(sheetId, 2, 2)?.spill).toEqual({
      kind: "child",
      anchor: { row: 2, col: 1 },
    });
  });

  it("supports reference-return CHOOSE/INDEX flows and nested subtotal handling end to end", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 1, 1, "20");
    engine.setCellInput(sheetId, 2, 1, "30");
    engine.setCellInput(sheetId, 3, 0, "=SUBTOTAL(9,A1:A3)");

    engine.setCellInput(sheetId, 0, 3, "=SUM(CHOOSE(2,A1:A3,B1:B3))");
    engine.setCellInput(sheetId, 1, 3, "=SUM(INDEX(A1:B3,0,2))");
    engine.setCellInput(sheetId, 2, 3, "=SUM(INDEX(A1:B3,2))");
    engine.setCellInput(sheetId, 3, 3, "=SUBTOTAL(9,A1:A4)");
    engine.setCellInput(sheetId, 4, 3, "=AGGREGATE(9,0,A1:A4)");
    engine.setCellInput(sheetId, 5, 3, "=AGGREGATE(9,4,A1:A4)");

    expect(cellValue(engine, sheetId, 3, 0)).toBe(6);
    expect(cellValue(engine, sheetId, 0, 3)).toBe(60);
    expect(cellValue(engine, sheetId, 1, 3)).toBe(60);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(22);
    expect(cellValue(engine, sheetId, 3, 3)).toBe(6);
    expect(cellValue(engine, sheetId, 4, 3)).toBe(6);
    expect(cellValue(engine, sheetId, 5, 3)).toBe(12);
  });

  it("spills whole-column INDEX results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 1, 1, "20");
    engine.setCellInput(sheetId, 2, 1, "30");

    engine.setCellInput(sheetId, 0, 3, "=INDEX(A1:B3,0,2)");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(10);
    expect(cellValue(engine, sheetId, 1, 3)).toBe(20);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(30);
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });
    expect(engine.getCellData(sheetId, 1, 3)?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 3 },
    });
  });

  it("spills INDEX projections over computed array sources from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");
    engine.setCellInput(sheetId, 2, 0, "7");
    engine.setCellInput(sheetId, 2, 1, "8");
    engine.setCellInput(sheetId, 2, 2, "9");

    engine.setCellInput(sheetId, 0, 4, "=INDEX(TAKE(A1:C3,2),0,2)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(5);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 2,
    });

    engine.setCellInput(sheetId, 1, 1, "50");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(50);
  });

  it("spills matched xlookup rows from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "apples");
    engine.setCellInput(sheetId, 1, 0, "bananas");
    engine.setCellInput(sheetId, 2, 0, "carrots");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 0, 2, "100");
    engine.setCellInput(sheetId, 1, 1, "20");
    engine.setCellInput(sheetId, 1, 2, "200");
    engine.setCellInput(sheetId, 2, 1, "30");
    engine.setCellInput(sheetId, 2, 2, "300");

    engine.setCellInput(sheetId, 0, 4, '=XLOOKUP("bananas",A1:A3,B1:C3)');

    expect(cellValue(engine, sheetId, 0, 4)).toBe(20);
    expect(cellValue(engine, sheetId, 0, 5)).toBe(200);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 1,
    });
    expect(engine.getCellData(sheetId, 0, 5)?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 4 },
    });
  });

  it("spills matched xlookup columns from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "Q1");
    engine.setCellInput(sheetId, 0, 1, "Q2");
    engine.setCellInput(sheetId, 0, 2, "Q3");
    engine.setCellInput(sheetId, 1, 0, "100");
    engine.setCellInput(sheetId, 1, 1, "125");
    engine.setCellInput(sheetId, 1, 2, "150");
    engine.setCellInput(sheetId, 2, 0, "10");
    engine.setCellInput(sheetId, 2, 1, "12.5");
    engine.setCellInput(sheetId, 2, 2, "15");

    engine.setCellInput(sheetId, 0, 4, '=XLOOKUP("Q2",A1:C1,A2:C3)');

    expect(cellValue(engine, sheetId, 0, 4)).toBe(125);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(12.5);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 2,
    });
    expect(engine.getCellData(sheetId, 1, 4)?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 4 },
    });
  });

  it("returns #SPILL! when a spill target is blocked and spills once the blocker is cleared", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 1, 1, "20");
    engine.setCellInput(sheetId, 2, 1, "30");
    engine.setCellInput(sheetId, 1, 3, "blocked");

    engine.setCellInput(sheetId, 0, 3, "=INDEX(A1:B3,0,2)");

    const blocked = engine.getCellData(sheetId, 0, 3)?.value;
    expect(blocked).toBeInstanceOf(SpreadsheetError);
    expect((blocked as SpreadsheetError).type).toBe(ErrorType.SPILL);
    expect(cellValue(engine, sheetId, 1, 3)).toBe("blocked");
    expect(engine.getCellData(sheetId, 2, 3)).toBeUndefined();

    engine.clearCells(sheetId, [{ row: 1, col: 3 }]);

    expect(cellValue(engine, sheetId, 0, 3)).toBe(10);
    expect(cellValue(engine, sheetId, 1, 3)).toBe(20);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(30);
  });

  it("clears an existing spill footprint when the anchor formula cell is replaced", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 1, 1, "20");
    engine.setCellInput(sheetId, 2, 1, "30");
    engine.setCellInput(sheetId, 0, 3, "=INDEX(A1:B3,0,2)");

    engine.setCellInput(sheetId, 0, 3, "99");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(99);
    expect(engine.getCellData(sheetId, 1, 3)).toBeUndefined();
    expect(engine.getCellData(sheetId, 2, 3)).toBeUndefined();
  });

  it("blocks a spill when a child cell is edited directly", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 0, 3, "=FILTER(A1:A3,A1:A3>0)");

    engine.setCellInput(sheetId, 1, 3, "99");

    expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("99");
    expect(cellValue(engine, sheetId, 1, 3)).toBe(99);
    expect(engine.getCellData(sheetId, 1, 3)?.spill).toBeUndefined();
    expect(engine.getCellData(sheetId, 2, 3)).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 3)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 0, 3)?.value as SpreadsheetError).type).toBe(ErrorType.SPILL);
  });

  it("spills lifted comparison results and preserves error cells", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "=NA()");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 0, 3, "=A1:A3>0");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(true);
    expect(engine.getCellData(sheetId, 1, 3)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 3)?.value as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(true);
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });
    expect(engine.getCellData(sheetId, 1, 3)?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 3 },
    });
  });

  it("spills lifted arithmetic results and preserves per-cell division errors", () => {
    engine.setCellInput(sheetId, 0, 0, "20");
    engine.setCellInput(sheetId, 1, 0, "30");
    engine.setCellInput(sheetId, 2, 0, "40");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 1, 1, "0");
    engine.setCellInput(sheetId, 2, 1, "5");
    engine.setCellInput(sheetId, 0, 3, "=A1:A3/B1:B3");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(2);
    expect(engine.getCellData(sheetId, 1, 3)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 3)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(8);
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });
  });

  it("spills lifted ROUND results and recalculates when source digits change", () => {
    engine.setCellInput(sheetId, 0, 0, "-5.4");
    engine.setCellInput(sheetId, 1, 0, "3.14159");
    engine.setCellInput(sheetId, 2, 0, "31415.92654");
    engine.setCellInput(sheetId, 0, 1, "0");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 2, 1, "-2");
    engine.setCellInput(sheetId, 0, 3, "=ROUND(A1:A3,B1:B3)");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(-5);
    expect(cellValue(engine, sheetId, 1, 3)).toBe(3.14);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(31400);
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    engine.setCellInput(sheetId, 1, 1, "1");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(-5);
    expect(cellValue(engine, sheetId, 1, 3)).toBe(3.1);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(31400);
  });

  it("spills lifted YEAR results and recalculates after source date edits", () => {
    engine.setCellInput(sheetId, 0, 0, "2024-01-02");
    engine.setCellInput(sheetId, 1, 0, "2025-12-31");
    engine.setCellInput(sheetId, 2, 0, "2026-07-04");
    engine.setCellInput(sheetId, 0, 3, "=YEAR(A1:A3)");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(2024);
    expect(cellValue(engine, sheetId, 1, 3)).toBe(2025);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(2026);
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    engine.setCellInput(sheetId, 2, 0, "2027-01-15");

    expect(cellValue(engine, sheetId, 2, 3)).toBe(2027);
  });

  it("spills lifted unary math helpers, preserves per-cell NUM errors, and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "4");
    engine.setCellInput(sheetId, 1, 0, "9");
    engine.setCellInput(sheetId, 2, 0, "-1");
    engine.setCellInput(sheetId, 3, 0, "0");
    engine.setCellInput(sheetId, 0, 1, "0");
    engine.setCellInput(sheetId, 1, 1, "180");
    engine.setCellInput(sheetId, 2, 1, "-90");
    engine.setCellInput(sheetId, 3, 1, "360");
    engine.setCellInput(sheetId, 0, 2, "0");
    engine.setCellInput(sheetId, 1, 2, `${Math.PI}`);
    engine.setCellInput(sheetId, 2, 2, `${-Math.PI / 2}`);
    engine.setCellInput(sheetId, 3, 2, `${2 * Math.PI}`);
    engine.setCellInput(sheetId, 0, 4, "=SQRT(A1:A4)");
    engine.setCellInput(sheetId, 0, 5, "=SIGN(A1:A4)");
    engine.setCellInput(sheetId, 0, 6, "=LN(A1:A4)");
    engine.setCellInput(sheetId, 0, 7, "=LOG10(A1:A4)");
    engine.setCellInput(sheetId, 0, 8, "=RADIANS(B1:B4)");
    engine.setCellInput(sheetId, 0, 9, "=DEGREES(C1:C4)");
    engine.setCellInput(sheetId, 0, 10, "=EXP(A1:A4)");
    engine.setCellInput(sheetId, 0, 11, "=SQRTPI(A1:A4)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(3);
    expect(engine.getCellData(sheetId, 2, 4)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 4)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(cellValue(engine, sheetId, 3, 4)).toBe(0);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(cellValue(engine, sheetId, 0, 5)).toBe(1);
    expect(cellValue(engine, sheetId, 2, 5)).toBe(-1);
    expect(cellValue(engine, sheetId, 3, 5)).toBe(0);

    expect(cellValue(engine, sheetId, 0, 6)).toBeCloseTo(Math.log(4));
    expect(engine.getCellData(sheetId, 2, 6)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 6)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(engine.getCellData(sheetId, 3, 6)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 6)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    expect(cellValue(engine, sheetId, 0, 7)).toBeCloseTo(Math.log10(4));
    expect(engine.getCellData(sheetId, 2, 7)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 7)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    expect(cellValue(engine, sheetId, 1, 8)).toBeCloseTo(Math.PI);
    expect(cellValue(engine, sheetId, 2, 8)).toBeCloseTo(-Math.PI / 2);
    expect(cellValue(engine, sheetId, 3, 8)).toBeCloseTo(2 * Math.PI);

    expect(cellValue(engine, sheetId, 1, 9)).toBeCloseTo(180);
    expect(cellValue(engine, sheetId, 2, 9)).toBeCloseTo(-90);
    expect(cellValue(engine, sheetId, 3, 9)).toBeCloseTo(360);

    expect(cellValue(engine, sheetId, 0, 10)).toBeCloseTo(Math.exp(4));
    expect(cellValue(engine, sheetId, 2, 10)).toBeCloseTo(Math.exp(-1));
    expect(cellValue(engine, sheetId, 1, 11)).toBeCloseTo(Math.sqrt(9 * Math.PI));
    expect(engine.getCellData(sheetId, 2, 11)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 11)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    engine.setCellInput(sheetId, 2, 0, "16");
    engine.setCellInput(sheetId, 1, 1, "90");
    engine.setCellInput(sheetId, 3, 2, `${Math.PI}`);

    expect(cellValue(engine, sheetId, 2, 4)).toBe(4);
    expect(cellValue(engine, sheetId, 2, 6)).toBeCloseTo(Math.log(16));
    expect(cellValue(engine, sheetId, 2, 7)).toBeCloseTo(Math.log10(16));
    expect(cellValue(engine, sheetId, 2, 10)).toBeCloseTo(Math.exp(16));
    expect(cellValue(engine, sheetId, 2, 11)).toBeCloseTo(Math.sqrt(16 * Math.PI));
    expect(cellValue(engine, sheetId, 1, 8)).toBeCloseTo(Math.PI / 2);
    expect(cellValue(engine, sheetId, 3, 9)).toBeCloseTo(180);
  });

  it("spills lifted binary math helpers, preserves per-cell errors, and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "8");
    engine.setCellInput(sheetId, 1, 0, "1000");
    engine.setCellInput(sheetId, 2, 0, "10");
    engine.setCellInput(sheetId, 3, 0, "16");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 1, "1");
    engine.setCellInput(sheetId, 3, 1, "0");
    engine.setCellInput(sheetId, 0, 2, "10");
    engine.setCellInput(sheetId, 1, 2, "100");
    engine.setCellInput(sheetId, 2, 2, "-10");
    engine.setCellInput(sheetId, 3, 2, "1000");
    engine.setCellInput(sheetId, 0, 3, "10");
    engine.setCellInput(sheetId, 1, 3, "-10");
    engine.setCellInput(sheetId, 2, 3, "5");
    engine.setCellInput(sheetId, 3, 3, "7");
    engine.setCellInput(sheetId, 0, 4, "3");
    engine.setCellInput(sheetId, 1, 4, "3");
    engine.setCellInput(sheetId, 2, 4, "0");
    engine.setCellInput(sheetId, 3, 4, "-4");
    engine.setCellInput(sheetId, 0, 5, "2");
    engine.setCellInput(sheetId, 1, 5, "3");
    engine.setCellInput(sheetId, 2, 5, "4");
    engine.setCellInput(sheetId, 3, 5, "5");
    engine.setCellInput(sheetId, 0, 6, "2");
    engine.setCellInput(sheetId, 1, 6, "3");
    engine.setCellInput(sheetId, 2, 6, "0.5");
    engine.setCellInput(sheetId, 3, 6, "2");
    engine.setCellInput(sheetId, 0, 7, "5");
    engine.setCellInput(sheetId, 1, 7, "-10");
    engine.setCellInput(sheetId, 2, 7, "9");
    engine.setCellInput(sheetId, 3, 7, "1");
    engine.setCellInput(sheetId, 0, 8, "2");
    engine.setCellInput(sheetId, 1, 8, "3");
    engine.setCellInput(sheetId, 2, 8, "0");
    engine.setCellInput(sheetId, 3, 8, "-4");
    engine.setCellInput(sheetId, 0, 10, "=LOG(A1:A4,B1:B4)");
    engine.setCellInput(sheetId, 0, 11, "=LOG(C1:C4)");
    engine.setCellInput(sheetId, 0, 12, "=MOD(D1:D4,E1:E4)");
    engine.setCellInput(sheetId, 0, 13, "=POWER(F1:F4,G1:G4)");
    engine.setCellInput(sheetId, 0, 14, "=QUOTIENT(H1:H4,I1:I4)");

    expect(cellValue(engine, sheetId, 0, 10)).toBeCloseTo(3);
    expect(cellValue(engine, sheetId, 1, 10)).toBeCloseTo(3);
    expect(engine.getCellData(sheetId, 2, 10)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 10)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    expect(engine.getCellData(sheetId, 3, 10)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 10)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(engine.getCellData(sheetId, 0, 10)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(cellValue(engine, sheetId, 0, 11)).toBeCloseTo(1);
    expect(cellValue(engine, sheetId, 1, 11)).toBeCloseTo(2);
    expect(engine.getCellData(sheetId, 2, 11)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 11)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(cellValue(engine, sheetId, 3, 11)).toBeCloseTo(3);

    expect(cellValue(engine, sheetId, 0, 12)).toBe(1);
    expect(cellValue(engine, sheetId, 1, 12)).toBe(2);
    expect(engine.getCellData(sheetId, 2, 12)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 12)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    expect(cellValue(engine, sheetId, 3, 12)).toBe(-1);

    expect(cellValue(engine, sheetId, 0, 13)).toBe(4);
    expect(cellValue(engine, sheetId, 1, 13)).toBe(27);
    expect(cellValue(engine, sheetId, 2, 13)).toBe(2);
    expect(cellValue(engine, sheetId, 3, 13)).toBe(25);

    expect(cellValue(engine, sheetId, 0, 14)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 14)).toBe(-3);
    expect(engine.getCellData(sheetId, 2, 14)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 14)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    expect(cellValue(engine, sheetId, 3, 14)).toBe(0);

    engine.setCellInput(sheetId, 2, 1, "5");
    engine.setCellInput(sheetId, 3, 1, "2");
    engine.setCellInput(sheetId, 2, 2, "10000");
    engine.setCellInput(sheetId, 2, 4, "4");
    engine.setCellInput(sheetId, 2, 6, "3");
    engine.setCellInput(sheetId, 2, 8, "2");

    expect(cellValue(engine, sheetId, 2, 10)).toBeCloseTo(Math.log(10) / Math.log(5));
    expect(cellValue(engine, sheetId, 3, 10)).toBeCloseTo(4);
    expect(cellValue(engine, sheetId, 2, 11)).toBeCloseTo(4);
    expect(cellValue(engine, sheetId, 2, 12)).toBe(1);
    expect(cellValue(engine, sheetId, 2, 13)).toBe(64);
    expect(cellValue(engine, sheetId, 2, 14)).toBe(4);
  });

  it("spills lifted ATAN2 and significance-rounding helpers, preserves per-cell errors, and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "-1");
    engine.setCellInput(sheetId, 2, 0, "0");
    engine.setCellInput(sheetId, 3, 0, "2");
    engine.setCellInput(sheetId, 0, 1, "0");
    engine.setCellInput(sheetId, 1, 1, "-1");
    engine.setCellInput(sheetId, 2, 1, "0");
    engine.setCellInput(sheetId, 3, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "2.5");
    engine.setCellInput(sheetId, 1, 2, "-2.5");
    engine.setCellInput(sheetId, 2, 2, "0");
    engine.setCellInput(sheetId, 3, 2, "3.5");
    engine.setCellInput(sheetId, 0, 3, "2");
    engine.setCellInput(sheetId, 1, 3, "2");
    engine.setCellInput(sheetId, 2, 3, "5");
    engine.setCellInput(sheetId, 3, 3, "-2");
    engine.setCellInput(sheetId, 0, 4, "-5.5");
    engine.setCellInput(sheetId, 1, 4, "-5.5");
    engine.setCellInput(sheetId, 2, 4, "4.2");
    engine.setCellInput(sheetId, 3, 4, "0");
    engine.setCellInput(sheetId, 0, 5, "2");
    engine.setCellInput(sheetId, 1, 5, "2");
    engine.setCellInput(sheetId, 2, 5, "-2");
    engine.setCellInput(sheetId, 3, 5, "5");
    engine.setCellInput(sheetId, 0, 6, "-1");
    engine.setCellInput(sheetId, 1, 6, "0");
    engine.setCellInput(sheetId, 2, 6, "0");
    engine.setCellInput(sheetId, 3, 6, "0");
    engine.setCellInput(sheetId, 0, 7, "-4.3");
    engine.setCellInput(sheetId, 1, 7, "4.3");
    engine.setCellInput(sheetId, 2, 7, "0");
    engine.setCellInput(sheetId, 3, 7, "7.1");
    engine.setCellInput(sheetId, 0, 8, "-2");
    engine.setCellInput(sheetId, 1, 8, "2");
    engine.setCellInput(sheetId, 2, 8, "5");
    engine.setCellInput(sheetId, 3, 8, "0.5");
    engine.setCellInput(sheetId, 0, 9, "1.3");
    engine.setCellInput(sheetId, 1, 9, "-1.3");
    engine.setCellInput(sheetId, 2, 9, "0");
    engine.setCellInput(sheetId, 3, 9, "5");
    engine.setCellInput(sheetId, 0, 10, "0.2");
    engine.setCellInput(sheetId, 1, 10, "-0.2");
    engine.setCellInput(sheetId, 2, 10, "2");
    engine.setCellInput(sheetId, 3, 10, "-2");
    engine.setCellInput(sheetId, 0, 12, "=ATAN2(A1:A4,B1:B4)");
    engine.setCellInput(sheetId, 0, 13, "=CEILING(C1:C4,D1:D4)");
    engine.setCellInput(sheetId, 0, 14, "=FLOOR(C1:C4,D1:D4)");
    engine.setCellInput(sheetId, 0, 15, "=CEILING.MATH(E1:E4,F1:F4,G1:G4)");
    engine.setCellInput(sheetId, 0, 16, "=FLOOR.MATH(E1:E4,F1:F4,G1:G4)");
    engine.setCellInput(sheetId, 0, 17, "=CEILING.PRECISE(H1:H4,I1:I4)");
    engine.setCellInput(sheetId, 0, 18, "=ISO.CEILING(H1:H4)");
    engine.setCellInput(sheetId, 0, 19, "=FLOOR.PRECISE(H1:H4,I1:I4)");
    engine.setCellInput(sheetId, 0, 20, "=MROUND(J1:J4,K1:K4)");

    expect(cellValue(engine, sheetId, 0, 12)).toBeCloseTo(0);
    expect(cellValue(engine, sheetId, 1, 12)).toBeCloseTo((-3 * Math.PI) / 4);
    expect(engine.getCellData(sheetId, 2, 12)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 12)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    expect(cellValue(engine, sheetId, 3, 12)).toBeCloseTo(Math.PI / 4);
    expect(engine.getCellData(sheetId, 0, 12)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(cellValue(engine, sheetId, 0, 13)).toBe(4);
    expect(cellValue(engine, sheetId, 1, 13)).toBe(-2);
    expect(cellValue(engine, sheetId, 2, 13)).toBe(0);
    expect(engine.getCellData(sheetId, 3, 13)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 13)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    expect(cellValue(engine, sheetId, 0, 14)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 14)).toBe(-4);
    expect(cellValue(engine, sheetId, 2, 14)).toBe(0);
    expect(engine.getCellData(sheetId, 3, 14)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 14)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    expect(cellValue(engine, sheetId, 0, 15)).toBe(-6);
    expect(cellValue(engine, sheetId, 1, 15)).toBe(-4);
    expect(cellValue(engine, sheetId, 2, 15)).toBe(6);
    expect(cellValue(engine, sheetId, 3, 15)).toBe(0);

    expect(cellValue(engine, sheetId, 0, 16)).toBe(-4);
    expect(cellValue(engine, sheetId, 1, 16)).toBe(-6);
    expect(cellValue(engine, sheetId, 2, 16)).toBe(4);
    expect(cellValue(engine, sheetId, 3, 16)).toBe(0);

    expect(cellValue(engine, sheetId, 0, 17)).toBe(-4);
    expect(cellValue(engine, sheetId, 1, 17)).toBe(6);
    expect(cellValue(engine, sheetId, 2, 17)).toBe(0);
    expect(cellValue(engine, sheetId, 3, 17)).toBe(7.5);

    expect(cellValue(engine, sheetId, 0, 18)).toBe(-4);
    expect(cellValue(engine, sheetId, 1, 18)).toBe(5);
    expect(cellValue(engine, sheetId, 2, 18)).toBe(0);
    expect(cellValue(engine, sheetId, 3, 18)).toBe(8);

    expect(cellValue(engine, sheetId, 0, 19)).toBe(-6);
    expect(cellValue(engine, sheetId, 1, 19)).toBe(4);
    expect(cellValue(engine, sheetId, 2, 19)).toBe(0);
    expect(cellValue(engine, sheetId, 3, 19)).toBe(7);

    expect(cellValue(engine, sheetId, 0, 20)).toBeCloseTo(1.4);
    expect(cellValue(engine, sheetId, 1, 20)).toBeCloseTo(-1.4);
    expect(cellValue(engine, sheetId, 2, 20)).toBe(0);
    expect(engine.getCellData(sheetId, 3, 20)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 20)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    engine.setCellInput(sheetId, 2, 1, "1");
    engine.setCellInput(sheetId, 3, 3, "2");
    engine.setCellInput(sheetId, 1, 6, "-1");
    engine.setCellInput(sheetId, 3, 8, "2");
    engine.setCellInput(sheetId, 3, 10, "2");

    expect(cellValue(engine, sheetId, 2, 12)).toBeCloseTo(Math.PI / 2);
    expect(cellValue(engine, sheetId, 3, 13)).toBe(4);
    expect(cellValue(engine, sheetId, 3, 14)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 15)).toBe(-6);
    expect(cellValue(engine, sheetId, 1, 16)).toBe(-4);
    expect(cellValue(engine, sheetId, 3, 17)).toBe(8);
    expect(cellValue(engine, sheetId, 3, 19)).toBe(6);
    expect(cellValue(engine, sheetId, 3, 20)).toBe(6);
  });

  it("spills lifted unary trig helpers, preserves per-cell errors, and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "0");
    engine.setCellInput(sheetId, 1, 0, `${Math.PI / 6}`);
    engine.setCellInput(sheetId, 2, 0, `${Math.PI / 4}`);
    engine.setCellInput(sheetId, 3, 0, `${-Math.PI / 4}`);
    engine.setCellInput(sheetId, 0, 1, "0");
    engine.setCellInput(sheetId, 1, 1, `${Math.PI / 4}`);
    engine.setCellInput(sheetId, 2, 1, `${-Math.PI / 4}`);
    engine.setCellInput(sheetId, 3, 1, `${Math.PI}`);
    engine.setCellInput(sheetId, 0, 2, "-1");
    engine.setCellInput(sheetId, 1, 2, "-0.5");
    engine.setCellInput(sheetId, 2, 2, "0.5");
    engine.setCellInput(sheetId, 3, 2, "2");
    engine.setCellInput(sheetId, 0, 3, "-2");
    engine.setCellInput(sheetId, 1, 3, "-0.5");
    engine.setCellInput(sheetId, 2, 3, "0.5");
    engine.setCellInput(sheetId, 3, 3, "2");
    engine.setCellInput(sheetId, 0, 5, "0");
    engine.setCellInput(sheetId, 1, 5, `${Math.PI / 3}`);
    engine.setCellInput(sheetId, 2, 5, `${Math.PI / 2}`);
    engine.setCellInput(sheetId, 3, 5, `${Math.PI}`);
    engine.setCellInput(sheetId, 0, 6, "1");
    engine.setCellInput(sheetId, 1, 6, "2");
    engine.setCellInput(sheetId, 2, 6, "0.5");
    engine.setCellInput(sheetId, 3, 6, "3");
    engine.setCellInput(sheetId, 0, 7, "-0.5");
    engine.setCellInput(sheetId, 1, 7, "0");
    engine.setCellInput(sheetId, 2, 7, "0.5");
    engine.setCellInput(sheetId, 3, 7, "1");
    engine.setCellInput(sheetId, 0, 9, "=SIN(A1:A4)");
    engine.setCellInput(sheetId, 0, 10, "=ACOS(C1:C4)");
    engine.setCellInput(sheetId, 0, 11, "=COT(B1:B4)");
    engine.setCellInput(sheetId, 0, 12, "=SEC(F1:F4)");
    engine.setCellInput(sheetId, 0, 13, "=SINH(D1:D4)");
    engine.setCellInput(sheetId, 0, 14, "=ACOSH(G1:G4)");
    engine.setCellInput(sheetId, 0, 15, "=ATANH(H1:H4)");

    expect(cellValue(engine, sheetId, 0, 9)).toBeCloseTo(0);
    expect(cellValue(engine, sheetId, 1, 9)).toBeCloseTo(0.5);
    expect(cellValue(engine, sheetId, 2, 9)).toBeCloseTo(Math.SQRT1_2);
    expect(cellValue(engine, sheetId, 3, 9)).toBeCloseTo(-Math.SQRT1_2);
    expect(engine.getCellData(sheetId, 0, 9)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(cellValue(engine, sheetId, 0, 10)).toBeCloseTo(Math.PI);
    expect(cellValue(engine, sheetId, 1, 10)).toBeCloseTo((2 * Math.PI) / 3);
    expect(cellValue(engine, sheetId, 2, 10)).toBeCloseTo(Math.PI / 3);
    expect(engine.getCellData(sheetId, 3, 10)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 10)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    expect(engine.getCellData(sheetId, 0, 11)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 0, 11)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    expect(cellValue(engine, sheetId, 1, 11)).toBeCloseTo(1);
    expect(cellValue(engine, sheetId, 2, 11)).toBeCloseTo(-1);
    expect(engine.getCellData(sheetId, 3, 11)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 11)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);

    expect(cellValue(engine, sheetId, 0, 12)).toBeCloseTo(1);
    expect(cellValue(engine, sheetId, 1, 12)).toBeCloseTo(2);
    expect(engine.getCellData(sheetId, 2, 12)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 12)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    expect(cellValue(engine, sheetId, 3, 12)).toBeCloseTo(-1);

    expect(cellValue(engine, sheetId, 0, 13)).toBeCloseTo(Math.sinh(-2));
    expect(cellValue(engine, sheetId, 1, 13)).toBeCloseTo(Math.sinh(-0.5));
    expect(cellValue(engine, sheetId, 2, 13)).toBeCloseTo(Math.sinh(0.5));
    expect(cellValue(engine, sheetId, 3, 13)).toBeCloseTo(Math.sinh(2));

    expect(cellValue(engine, sheetId, 0, 14)).toBeCloseTo(0);
    expect(cellValue(engine, sheetId, 1, 14)).toBeCloseTo(Math.acosh(2));
    expect(engine.getCellData(sheetId, 2, 14)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 14)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(cellValue(engine, sheetId, 3, 14)).toBeCloseTo(Math.acosh(3));

    expect(cellValue(engine, sheetId, 0, 15)).toBeCloseTo(Math.atanh(-0.5));
    expect(cellValue(engine, sheetId, 1, 15)).toBeCloseTo(0);
    expect(cellValue(engine, sheetId, 2, 15)).toBeCloseTo(Math.atanh(0.5));
    expect(engine.getCellData(sheetId, 3, 15)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 15)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    engine.setCellInput(sheetId, 3, 0, "0");
    engine.setCellInput(sheetId, 3, 2, "0.5");
    engine.setCellInput(sheetId, 0, 1, `${Math.PI / 4}`);
    engine.setCellInput(sheetId, 2, 5, `${Math.PI / 3}`);
    engine.setCellInput(sheetId, 0, 3, "0");
    engine.setCellInput(sheetId, 2, 6, "4");
    engine.setCellInput(sheetId, 3, 7, "0.5");

    expect(cellValue(engine, sheetId, 3, 9)).toBeCloseTo(0);
    expect(cellValue(engine, sheetId, 3, 10)).toBeCloseTo(Math.PI / 3);
    expect(cellValue(engine, sheetId, 0, 11)).toBeCloseTo(1);
    expect(cellValue(engine, sheetId, 2, 12)).toBeCloseTo(2);
    expect(cellValue(engine, sheetId, 0, 13)).toBeCloseTo(0);
    expect(cellValue(engine, sheetId, 2, 14)).toBeCloseTo(Math.acosh(4));
    expect(cellValue(engine, sheetId, 3, 15)).toBeCloseTo(Math.atanh(0.5));
  });

  it("spills lifted LEFT results, preserves per-cell errors, and recalculates after length edits", () => {
    engine.setCellInput(sheetId, 0, 0, "alpha");
    engine.setCellInput(sheetId, 1, 0, "beta");
    engine.setCellInput(sheetId, 2, 0, "gamma");
    engine.setCellInput(sheetId, 0, 1, "1");
    engine.setCellInput(sheetId, 1, 1, "-1");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 0, 3, "=LEFT(A1:A3,B1:B3)");

    expect(cellValue(engine, sheetId, 0, 3)).toBe("a");
    expect(engine.getCellData(sheetId, 1, 3)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 3)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(cellValue(engine, sheetId, 2, 3)).toBe("gam");
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    engine.setCellInput(sheetId, 1, 1, "2");

    expect(cellValue(engine, sheetId, 0, 3)).toBe("a");
    expect(cellValue(engine, sheetId, 1, 3)).toBe("be");
    expect(cellValue(engine, sheetId, 2, 3)).toBe("gam");
  });

  it("spills lifted RIGHT results with omitted defaults and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "alpha");
    engine.setCellInput(sheetId, 1, 0, "bet");
    engine.setCellInput(sheetId, 2, 0, "omic");
    engine.setCellInput(sheetId, 0, 3, "=RIGHT(A1:A3)");

    expect(cellValue(engine, sheetId, 0, 3)).toBe("a");
    expect(cellValue(engine, sheetId, 1, 3)).toBe("t");
    expect(cellValue(engine, sheetId, 2, 3)).toBe("c");
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    engine.setCellInput(sheetId, 1, 0, "buzz");

    expect(cellValue(engine, sheetId, 0, 3)).toBe("a");
    expect(cellValue(engine, sheetId, 1, 3)).toBe("z");
    expect(cellValue(engine, sheetId, 2, 3)).toBe("c");
  });

  it("spills lifted CHAR, CODE, and T results with per-cell validation and recalculation", () => {
    engine.setCellInput(sheetId, 0, 0, "65");
    engine.setCellInput(sheetId, 1, 0, "66");
    engine.setCellInput(sheetId, 2, 0, "0");
    engine.setCellInput(sheetId, 3, 0, "67");
    engine.setCellInput(sheetId, 0, 1, "Alpha");
    engine.setCellInput(sheetId, 1, 1, "");
    engine.setCellInput(sheetId, 2, 1, "=1/0");
    engine.setCellInput(sheetId, 3, 1, "beta");
    engine.setCellInput(sheetId, 0, 2, "hello");
    engine.setCellInput(sheetId, 1, 2, "42");
    engine.setCellInput(sheetId, 2, 2, "TRUE");
    engine.setCellInput(sheetId, 3, 2, "=NA()");
    engine.setCellInput(sheetId, 0, 4, "=CHAR(A1:A4)");
    engine.setCellInput(sheetId, 0, 5, "=CODE(B1:B4)");
    engine.setCellInput(sheetId, 0, 6, "=T(C1:C4)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe("A");
    expect(cellValue(engine, sheetId, 1, 4)).toBe("B");
    expect(engine.getCellData(sheetId, 2, 4)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 4)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(cellValue(engine, sheetId, 3, 4)).toBe("C");
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(cellValue(engine, sheetId, 0, 5)).toBe(65);
    expect(engine.getCellData(sheetId, 1, 5)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 5)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(engine.getCellData(sheetId, 2, 5)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 5)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    expect(cellValue(engine, sheetId, 3, 5)).toBe(98);

    expect(cellValue(engine, sheetId, 0, 6)).toBe("hello");
    expect(cellValue(engine, sheetId, 1, 6)).toBe("");
    expect(cellValue(engine, sheetId, 2, 6)).toBe("");
    expect(engine.getCellData(sheetId, 3, 6)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 6)?.value as SpreadsheetError).type).toBe(ErrorType.NA);

    engine.setCellInput(sheetId, 2, 0, "68");
    engine.setCellInput(sheetId, 1, 1, "!");
    engine.setCellInput(sheetId, 1, 2, "world");

    expect(cellValue(engine, sheetId, 2, 4)).toBe("D");
    expect(cellValue(engine, sheetId, 1, 5)).toBe(33);
    expect(cellValue(engine, sheetId, 1, 6)).toBe("world");
  });

  it("spills lifted ROMAN and ARABIC results with per-cell validation and recalculation", () => {
    engine.setCellInput(sheetId, 0, 0, "499");
    engine.setCellInput(sheetId, 1, 0, "499");
    engine.setCellInput(sheetId, 2, 0, "499");
    engine.setCellInput(sheetId, 3, 0, "9");
    engine.setCellInput(sheetId, 0, 1, "0");
    engine.setCellInput(sheetId, 1, 1, "4");
    engine.setCellInput(sheetId, 2, 1, "5");
    engine.setCellInput(sheetId, 3, 1, "TRUE");
    engine.setCellInput(sheetId, 0, 2, "mxmvii");
    engine.setCellInput(sheetId, 1, 2, "ID");
    engine.setCellInput(sheetId, 2, 2, "oops");
    engine.setCellInput(sheetId, 3, 2, "-MMXI");
    engine.setCellInput(sheetId, 0, 4, "=ROMAN(A1:A4,B1:B4)");
    engine.setCellInput(sheetId, 0, 5, "=ARABIC(C1:C4)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe("CDXCIX");
    expect(cellValue(engine, sheetId, 1, 4)).toBe("ID");
    expect(engine.getCellData(sheetId, 2, 4)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 4)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(cellValue(engine, sheetId, 3, 4)).toBe("IX");
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(cellValue(engine, sheetId, 0, 5)).toBe(1997);
    expect(cellValue(engine, sheetId, 1, 5)).toBe(499);
    expect(engine.getCellData(sheetId, 2, 5)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 5)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(cellValue(engine, sheetId, 3, 5)).toBe(-2011);

    engine.setCellInput(sheetId, 2, 1, "1");
    engine.setCellInput(sheetId, 2, 2, "X");

    expect(cellValue(engine, sheetId, 2, 4)).toBe("LDVLIV");
    expect(cellValue(engine, sheetId, 2, 5)).toBe(10);
  });

  it("spills lifted TEXT, DOLLAR, and FIXED results and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "1234.567");
    engine.setCellInput(sheetId, 1, 0, "-89.5");
    engine.setCellInput(sheetId, 2, 0, "oops");
    engine.setCellInput(sheetId, 0, 1, '="0.0"');
    engine.setCellInput(sheetId, 1, 1, '="0.00"');
    engine.setCellInput(sheetId, 2, 1, '="0"');
    engine.setCellInput(sheetId, 0, 2, "1");
    engine.setCellInput(sheetId, 1, 2, "0");
    engine.setCellInput(sheetId, 2, 2, "2");
    engine.setCellInput(sheetId, 0, 3, "FALSE");
    engine.setCellInput(sheetId, 1, 3, "TRUE");
    engine.setCellInput(sheetId, 2, 3, "FALSE");
    engine.setCellInput(sheetId, 0, 5, "=TEXT(A1:A3,B1:B3)");
    engine.setCellInput(sheetId, 0, 6, "=DOLLAR(A1:A3,C1:C3)");
    engine.setCellInput(sheetId, 0, 7, "=FIXED(A1:A3,C1:C3,D1:D3)");

    expect(cellValue(engine, sheetId, 0, 5)).toBe("1234.6");
    expect(cellValue(engine, sheetId, 1, 5)).toBe("-89.50");
    expect(engine.getCellData(sheetId, 2, 5)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 5)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(engine.getCellData(sheetId, 0, 5)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(cellValue(engine, sheetId, 0, 6)).toBe("$1,234.6");
    expect(cellValue(engine, sheetId, 1, 6)).toBe("($90)");
    expect(engine.getCellData(sheetId, 2, 6)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 6)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);

    expect(cellValue(engine, sheetId, 0, 7)).toBe("1,234.6");
    expect(cellValue(engine, sheetId, 1, 7)).toBe("-90");
    expect(engine.getCellData(sheetId, 2, 7)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 7)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);

    engine.setCellInput(sheetId, 2, 0, "45.678");
    engine.setCellInput(sheetId, 0, 3, "TRUE");

    expect(cellValue(engine, sheetId, 2, 5)).toBe("46");
    expect(cellValue(engine, sheetId, 2, 6)).toBe("$45.68");
    expect(cellValue(engine, sheetId, 0, 7)).toBe("1234.6");
    expect(cellValue(engine, sheetId, 2, 7)).toBe("45.68");
  });

  it("spills lifted FIXED results with omitted defaults and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "1234.567");
    engine.setCellInput(sheetId, 1, 0, "-89.5");
    engine.setCellInput(sheetId, 2, 0, "oops");
    engine.setCellInput(sheetId, 0, 5, "=FIXED(A1:A3)");

    expect(cellValue(engine, sheetId, 0, 5)).toBe("1,234.57");
    expect(cellValue(engine, sheetId, 1, 5)).toBe("-89.50");
    expect(engine.getCellData(sheetId, 2, 5)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 5)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(engine.getCellData(sheetId, 0, 5)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    engine.setCellInput(sheetId, 2, 0, "45.678");

    expect(cellValue(engine, sheetId, 2, 5)).toBe("45.68");
  });

  it("spills lifted IF results, ignores unselected branch errors, and recalculates after condition edits", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "0");
    engine.setCellInput(sheetId, 2, 0, "2");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 1, 1, "20");
    engine.setCellInput(sheetId, 2, 1, "30");
    engine.setCellInput(sheetId, 0, 2, "=NA()");
    engine.setCellInput(sheetId, 1, 2, "200");
    engine.setCellInput(sheetId, 2, 2, "=1/0");
    engine.setCellInput(sheetId, 0, 3, "=IF(A1:A3>0,B1:B3,C1:C3)");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(10);
    expect(cellValue(engine, sheetId, 1, 3)).toBe(200);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(30);
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    engine.setCellInput(sheetId, 1, 0, "2");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(10);
    expect(cellValue(engine, sheetId, 1, 3)).toBe(20);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(30);
  });

  it("spills lifted IFERROR results, ignores unselected fallback errors, and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "1.5");
    engine.setCellInput(sheetId, 1, 0, "oops");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 0, 1, "=NA()");
    engine.setCellInput(sheetId, 1, 1, "200");
    engine.setCellInput(sheetId, 2, 1, "=1/0");
    engine.setCellInput(sheetId, 0, 3, "=IFERROR(VALUE(A1:A3),B1:B3)");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(1.5);
    expect(cellValue(engine, sheetId, 1, 3)).toBe(200);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(3);
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    engine.setCellInput(sheetId, 2, 0, "oops");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(1.5);
    expect(cellValue(engine, sheetId, 1, 3)).toBe(200);
    expect(engine.getCellData(sheetId, 2, 3)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 3)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
  });

  it("spills lifted IFS results, ignores unselected condition errors, and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "0");
    engine.setCellInput(sheetId, 2, 0, "0");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 1, 1, "20");
    engine.setCellInput(sheetId, 2, 1, "30");
    engine.setCellInput(sheetId, 0, 2, "=NA()");
    engine.setCellInput(sheetId, 1, 2, "1");
    engine.setCellInput(sheetId, 2, 2, "0");
    engine.setCellInput(sheetId, 0, 3, "100");
    engine.setCellInput(sheetId, 1, 3, "=1/0");
    engine.setCellInput(sheetId, 2, 3, "300");
    engine.setCellInput(sheetId, 0, 4, "1000");
    engine.setCellInput(sheetId, 1, 4, "2000");
    engine.setCellInput(sheetId, 2, 4, "3000");
    engine.setCellInput(sheetId, 0, 6, "=IFS(A1:A3>0,B1:B3,C1:C3>0,D1:D3,TRUE,E1:E3)");

    expect(cellValue(engine, sheetId, 0, 6)).toBe(10);
    expect(engine.getCellData(sheetId, 1, 6)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 6)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    expect(cellValue(engine, sheetId, 2, 6)).toBe(3000);
    expect(engine.getCellData(sheetId, 0, 6)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    engine.setCellInput(sheetId, 2, 2, "2");

    expect(cellValue(engine, sheetId, 0, 6)).toBe(10);
    expect((engine.getCellData(sheetId, 1, 6)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    expect(cellValue(engine, sheetId, 2, 6)).toBe(300);
  });

  it("spills lifted SWITCH results, ignores later case errors, and recalculates after expression edits", () => {
    engine.setCellInput(sheetId, 0, 0, "a");
    engine.setCellInput(sheetId, 1, 0, "b");
    engine.setCellInput(sheetId, 2, 0, "c");
    engine.setCellInput(sheetId, 3, 0, "d");
    engine.setCellInput(sheetId, 0, 1, "a");
    engine.setCellInput(sheetId, 1, 1, "x");
    engine.setCellInput(sheetId, 2, 1, "z");
    engine.setCellInput(sheetId, 3, 1, "w");
    engine.setCellInput(sheetId, 0, 2, "10");
    engine.setCellInput(sheetId, 1, 2, "20");
    engine.setCellInput(sheetId, 2, 2, "30");
    engine.setCellInput(sheetId, 3, 2, "40");
    engine.setCellInput(sheetId, 0, 3, "=NA()");
    engine.setCellInput(sheetId, 1, 3, "b");
    engine.setCellInput(sheetId, 2, 3, "c");
    engine.setCellInput(sheetId, 3, 3, "q");
    engine.setCellInput(sheetId, 0, 4, "100");
    engine.setCellInput(sheetId, 1, 4, "=1/0");
    engine.setCellInput(sheetId, 2, 4, "300");
    engine.setCellInput(sheetId, 3, 4, "400");
    engine.setCellInput(sheetId, 0, 5, "1000");
    engine.setCellInput(sheetId, 1, 5, "2000");
    engine.setCellInput(sheetId, 2, 5, "3000");
    engine.setCellInput(sheetId, 3, 5, "4000");
    engine.setCellInput(sheetId, 0, 7, "=SWITCH(A1:A4,B1:B4,C1:C4,D1:D4,E1:E4,F1:F4)");

    expect(cellValue(engine, sheetId, 0, 7)).toBe(10);
    expect(engine.getCellData(sheetId, 1, 7)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 7)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    expect(cellValue(engine, sheetId, 2, 7)).toBe(300);
    expect(cellValue(engine, sheetId, 3, 7)).toBe(4000);
    expect(engine.getCellData(sheetId, 0, 7)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    engine.setCellInput(sheetId, 3, 0, "w");

    expect(cellValue(engine, sheetId, 0, 7)).toBe(10);
    expect((engine.getCellData(sheetId, 1, 7)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);
    expect(cellValue(engine, sheetId, 2, 7)).toBe(300);
    expect(cellValue(engine, sheetId, 3, 7)).toBe(40);
  });

  it("spills lifted financial helpers and recalculates after source edits", () => {
    engine.setCellInput(sheetId, 0, 0, "0");
    engine.setCellInput(sheetId, 1, 0, "0.05");
    engine.setCellInput(sheetId, 2, 0, "0");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 2, 1, "0");
    engine.setCellInput(sheetId, 0, 2, "-100");
    engine.setCellInput(sheetId, 1, 2, "-100");
    engine.setCellInput(sheetId, 2, 2, "-100");
    engine.setCellInput(sheetId, 0, 3, "0");
    engine.setCellInput(sheetId, 1, 3, "100");
    engine.setCellInput(sheetId, 2, 3, "200");
    engine.setCellInput(sheetId, 0, 4, "0");
    engine.setCellInput(sheetId, 1, 4, "1");
    engine.setCellInput(sheetId, 2, 4, "0");
    engine.setCellInput(sheetId, 0, 5, "10");
    engine.setCellInput(sheetId, 1, 5, "5");
    engine.setCellInput(sheetId, 2, 5, "0");
    engine.setCellInput(sheetId, 0, 6, "1");
    engine.setCellInput(sheetId, 1, 6, "6");
    engine.setCellInput(sheetId, 2, 6, "1");
    engine.setCellInput(sheetId, 0, 7, "1.02");
    engine.setCellInput(sheetId, 1, 7, "1.1");
    engine.setCellInput(sheetId, 2, 7, "1.02");
    engine.setCellInput(sheetId, 0, 8, "16");
    engine.setCellInput(sheetId, 1, 8, "32");
    engine.setCellInput(sheetId, 2, 8, "0.5");
    engine.setCellInput(sheetId, 0, 9, "100");
    engine.setCellInput(sheetId, 1, 9, "200");
    engine.setCellInput(sheetId, 2, 9, "300");
    engine.setCellInput(sheetId, 0, 10, "0.1");
    engine.setCellInput(sheetId, 2, 10, "0.2");
    engine.setCellInput(sheetId, 0, 12, "=PV(A1:A3,B1:B3,C1:C3,D1:D3,E1:E3)");
    engine.setCellInput(sheetId, 0, 13, "=SYD(30000,7500,F1:F3,G1:G3)");
    engine.setCellInput(sheetId, 0, 14, "=DOLLARDE(H1:H3,I1:I3)");
    engine.setCellInput(sheetId, 0, 15, "=FVSCHEDULE(J1:J3,K1:K3)");

    expect(cellValue(engine, sheetId, 0, 12)).toBe(1000);
    expect(cellValue(engine, sheetId, 1, 12)).toBeCloseTo(
      -(-100 * 1.05 * ((1 - Math.pow(1.05, -5)) / 0.05) + 100 * Math.pow(1.05, -5)),
    );
    expect(cellValue(engine, sheetId, 2, 12)).toBe(-200);
    expect(engine.getCellData(sheetId, 0, 12)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(cellValue(engine, sheetId, 0, 13)).toBeCloseTo(4090.909090909091);
    expect(engine.getCellData(sheetId, 1, 13)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 13)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(engine.getCellData(sheetId, 2, 13)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 13)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    expect(cellValue(engine, sheetId, 0, 14)).toBe(1.125);
    expect(cellValue(engine, sheetId, 1, 14)).toBe(1.3125);
    expect(engine.getCellData(sheetId, 2, 14)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 14)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);

    expect(cellValue(engine, sheetId, 0, 15)).toBe(132);
    expect(cellValue(engine, sheetId, 1, 15)).toBe(264);
    expect(cellValue(engine, sheetId, 2, 15)).toBe(396);

    engine.setCellInput(sheetId, 2, 1, "4");
    engine.setCellInput(sheetId, 2, 5, "4");
    engine.setCellInput(sheetId, 1, 6, "5");
    engine.setCellInput(sheetId, 2, 8, "16");
    engine.setCellInput(sheetId, 2, 10, "0.3");

    expect(cellValue(engine, sheetId, 2, 12)).toBe(200);
    expect(cellValue(engine, sheetId, 1, 13)).toBeCloseTo(1500);
    expect(cellValue(engine, sheetId, 2, 13)).toBeCloseTo(9000);
    expect(cellValue(engine, sheetId, 2, 14)).toBe(1.125);
    expect(cellValue(engine, sheetId, 0, 15)).toBeCloseTo(143);
    expect(cellValue(engine, sheetId, 1, 15)).toBeCloseTo(286);
    expect(cellValue(engine, sheetId, 2, 15)).toBeCloseTo(429);
  });

  it("spills lifted PV results with omitted defaults and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "0");
    engine.setCellInput(sheetId, 1, 0, "0.05");
    engine.setCellInput(sheetId, 2, 0, "0");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 2, 1, "0");
    engine.setCellInput(sheetId, 0, 2, "-100");
    engine.setCellInput(sheetId, 1, 2, "-100");
    engine.setCellInput(sheetId, 2, 2, "-100");
    engine.setCellInput(sheetId, 0, 12, "=PV(A1:A3,B1:B3,C1:C3)");

    expect(cellValue(engine, sheetId, 0, 12)).toBe(1000);
    expect(cellValue(engine, sheetId, 1, 12)).toBeCloseTo(
      -(-100 * ((1 - Math.pow(1.05, -5)) / 0.05)),
    );
    expect(cellValue(engine, sheetId, 2, 12)).toBe(0);
    expect(engine.getCellData(sheetId, 0, 12)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    engine.setCellInput(sheetId, 1, 0, "0");
    engine.setCellInput(sheetId, 2, 1, "4");

    expect(cellValue(engine, sheetId, 1, 12)).toBe(500);
    expect(cellValue(engine, sheetId, 2, 12)).toBe(400);
  });

  it("spills lifted financial depreciation helpers and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "1000000");
    engine.setCellInput(sheetId, 1, 0, "1000");
    engine.setCellInput(sheetId, 2, 0, "0");
    engine.setCellInput(sheetId, 0, 1, "100000");
    engine.setCellInput(sheetId, 1, 1, "100");
    engine.setCellInput(sheetId, 2, 1, "0");
    engine.setCellInput(sheetId, 0, 2, "6");
    engine.setCellInput(sheetId, 1, 2, "5");
    engine.setCellInput(sheetId, 2, 2, "5");
    engine.setCellInput(sheetId, 0, 3, "1");
    engine.setCellInput(sheetId, 1, 3, "6");
    engine.setCellInput(sheetId, 2, 3, "1");
    engine.setCellInput(sheetId, 0, 4, "7");
    engine.setCellInput(sheetId, 1, 4, "12");
    engine.setCellInput(sheetId, 2, 4, "12");
    engine.setCellInput(sheetId, 0, 5, "2400");
    engine.setCellInput(sheetId, 1, 5, "2400");
    engine.setCellInput(sheetId, 2, 5, "2400");
    engine.setCellInput(sheetId, 0, 6, "300");
    engine.setCellInput(sheetId, 1, 6, "300");
    engine.setCellInput(sheetId, 2, 6, "300");
    engine.setCellInput(sheetId, 0, 7, "3650");
    engine.setCellInput(sheetId, 1, 7, "10");
    engine.setCellInput(sheetId, 2, 7, "10");
    engine.setCellInput(sheetId, 0, 8, "1");
    engine.setCellInput(sheetId, 1, 8, "10");
    engine.setCellInput(sheetId, 2, 8, "0");
    engine.setCellInput(sheetId, 0, 9, "0");
    engine.setCellInput(sheetId, 1, 9, "0");
    engine.setCellInput(sheetId, 2, 9, "6");
    engine.setCellInput(sheetId, 0, 10, "1");
    engine.setCellInput(sheetId, 1, 10, "0.875");
    engine.setCellInput(sheetId, 2, 10, "10");
    engine.setCellInput(sheetId, 0, 11, "2");
    engine.setCellInput(sheetId, 1, 11, "1.5");
    engine.setCellInput(sheetId, 2, 11, "2");
    engine.setCellInput(sheetId, 0, 12, "=TRUE");
    engine.setCellInput(sheetId, 0, 13, "=DB(A1:A3,B1:B3,C1:C3,D1:D3,E1:E3)");
    engine.setCellInput(sheetId, 0, 14, "=DDB(F1:F3,G1:G3,H1:H3,I1:I3)");
    engine.setCellInput(sheetId, 0, 15, "=VDB(F1:F3,G1:G3,H1:H3,J1:J3,K1:K3,L1:L3,M1)");

    expect(cellValue(engine, sheetId, 0, 13)).toBeCloseTo(186083.33333333334, 12);
    expect(engine.getCellData(sheetId, 1, 13)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 13)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(cellValue(engine, sheetId, 2, 13)).toBe(0);
    expect(engine.getCellData(sheetId, 0, 13)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(cellValue(engine, sheetId, 0, 14)).toBeCloseTo(1.3150684931506849, 12);
    expect(cellValue(engine, sheetId, 1, 14)).toBeCloseTo(22.122547200000042, 12);
    expect(engine.getCellData(sheetId, 2, 14)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 14)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    expect(cellValue(engine, sheetId, 0, 15)).toBeCloseTo(1.3150684931506849, 12);
    expect(cellValue(engine, sheetId, 1, 15)).toBeCloseTo(315, 12);
    expect(cellValue(engine, sheetId, 2, 15)).toBeCloseTo(329.1456000000001, 12);

    engine.setCellInput(sheetId, 1, 3, "5");
    engine.setCellInput(sheetId, 2, 8, "1");
    engine.setCellInput(sheetId, 1, 11, "2");

    expect(cellValue(engine, sheetId, 1, 13)).toBeCloseTo(58.49837512884903, 12);
    expect(cellValue(engine, sheetId, 2, 14)).toBe(480);
    expect(cellValue(engine, sheetId, 1, 15)).toBeCloseTo(420, 12);
  });

  it("spills lifted financial TVM follow-ons and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "0.008333333333333333");
    engine.setCellInput(sheetId, 1, 0, "0.05");
    engine.setCellInput(sheetId, 2, 0, "0");
    engine.setCellInput(sheetId, 0, 1, "1");
    engine.setCellInput(sheetId, 1, 1, "0");
    engine.setCellInput(sheetId, 2, 1, "1");
    engine.setCellInput(sheetId, 0, 2, "24");
    engine.setCellInput(sheetId, 1, 2, "12");
    engine.setCellInput(sheetId, 2, 2, "10");
    engine.setCellInput(sheetId, 0, 3, "2000");
    engine.setCellInput(sheetId, 1, 3, "1000");
    engine.setCellInput(sheetId, 2, 3, "1000");
    engine.setCellInput(sheetId, 0, 4, "0.05");
    engine.setCellInput(sheetId, 1, 4, "0.008333333333333333");
    engine.setCellInput(sheetId, 2, 4, "0");
    engine.setCellInput(sheetId, 0, 5, "1");
    engine.setCellInput(sheetId, 1, 5, "1");
    engine.setCellInput(sheetId, 2, 5, "1");
    engine.setCellInput(sheetId, 0, 6, "10");
    engine.setCellInput(sheetId, 1, 6, "36");
    engine.setCellInput(sheetId, 2, 6, "10");
    engine.setCellInput(sheetId, 0, 7, "1000");
    engine.setCellInput(sheetId, 1, 7, "8000");
    engine.setCellInput(sheetId, 2, 7, "1000");
    engine.setCellInput(sheetId, 0, 8, "0");
    engine.setCellInput(sheetId, 1, 8, "0");
    engine.setCellInput(sheetId, 2, 8, "0");
    engine.setCellInput(sheetId, 0, 9, "1");
    engine.setCellInput(sheetId, 1, 9, "0");
    engine.setCellInput(sheetId, 2, 9, "0");
    engine.setCellInput(sheetId, 0, 10, "0.05");
    engine.setCellInput(sheetId, 1, 10, "0.05");
    engine.setCellInput(sheetId, 2, 10, "0.05");
    engine.setCellInput(sheetId, 0, 11, "1");
    engine.setCellInput(sheetId, 1, 11, "6");
    engine.setCellInput(sheetId, 2, 11, "1");
    engine.setCellInput(sheetId, 0, 12, "10");
    engine.setCellInput(sheetId, 1, 12, "6");
    engine.setCellInput(sheetId, 2, 12, "0");
    engine.setCellInput(sheetId, 0, 13, "1000");
    engine.setCellInput(sheetId, 1, 13, "200");
    engine.setCellInput(sheetId, 2, 13, "100");
    engine.setCellInput(sheetId, 0, 14, "0.0525");
    engine.setCellInput(sheetId, 1, 14, "0.1");
    engine.setCellInput(sheetId, 2, 14, "=TRUE");
    engine.setCellInput(sheetId, 0, 15, "4");
    engine.setCellInput(sheetId, 1, 15, "12");
    engine.setCellInput(sheetId, 2, 15, "4");
    engine.setCellInput(sheetId, 0, 16, "0.05354266737075819");
    engine.setCellInput(sheetId, 1, 16, "0.10471306744129683");
    engine.setCellInput(sheetId, 2, 16, "oops");
    engine.setCellInput(sheetId, 0, 17, "4");
    engine.setCellInput(sheetId, 1, 17, "12");
    engine.setCellInput(sheetId, 2, 17, "4");
    engine.setCellInput(sheetId, 0, 18, "0.1");
    engine.setCellInput(sheetId, 1, 18, "0.05");
    engine.setCellInput(sheetId, 2, 18, "=TRUE");
    engine.setCellInput(sheetId, 0, 19, "100");
    engine.setCellInput(sheetId, 1, 19, "100");
    engine.setCellInput(sheetId, 2, 19, "100");
    engine.setCellInput(sheetId, 0, 20, "121");
    engine.setCellInput(sheetId, 1, 20, "110.25");
    engine.setCellInput(sheetId, 2, 20, "121");
    engine.setCellInput(sheetId, 0, 22, "=PPMT(A1:A3,B1:B3,C1:C3,D1:D3)");
    engine.setCellInput(sheetId, 0, 23, "=IPMT(E1:E3,F1:F3,G1:G3,H1:H3,I1:I3,J1:J3)");
    engine.setCellInput(sheetId, 0, 24, "=ISPMT(K1:K3,L1:L3,M1:M3,N1:N3)");
    engine.setCellInput(sheetId, 0, 25, "=EFFECT(O1:O3,P1:P3)");
    engine.setCellInput(sheetId, 0, 26, "=NOMINAL(Q1:Q3,R1:R3)");
    engine.setCellInput(sheetId, 0, 27, "=PDURATION(S1:S3,T1:T3,U1:U3)");

    expect(cellValue(engine, sheetId, 0, 22)).toBeCloseTo(-75.62318600836664, 12);
    expect(engine.getCellData(sheetId, 1, 22)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 22)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(cellValue(engine, sheetId, 2, 22)).toBe(-100);
    expect(engine.getCellData(sheetId, 0, 22)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(cellValue(engine, sheetId, 0, 23)).toBe(0);
    expect(cellValue(engine, sheetId, 1, 23)).toBeCloseTo(-66.66666666666667, 12);
    expect(cellValue(engine, sheetId, 2, 23)).toBe(0);

    expect(cellValue(engine, sheetId, 0, 24)).toBe(-45);
    expect(cellValue(engine, sheetId, 1, 24)).toBe(0);
    expect(engine.getCellData(sheetId, 2, 24)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 24)?.value as SpreadsheetError).type).toBe(ErrorType.DIV0);

    expect(cellValue(engine, sheetId, 0, 25)).toBeCloseTo(0.05354266737075819, 12);
    expect(cellValue(engine, sheetId, 1, 25)).toBeCloseTo(0.10471306744129683, 12);
    expect(engine.getCellData(sheetId, 2, 25)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 25)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);

    expect(cellValue(engine, sheetId, 0, 26)).toBeCloseTo(0.0525, 12);
    expect(cellValue(engine, sheetId, 1, 26)).toBeCloseTo(0.1, 12);
    expect(engine.getCellData(sheetId, 2, 26)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 26)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);

    expect(cellValue(engine, sheetId, 0, 27)).toBeCloseTo(2, 12);
    expect(cellValue(engine, sheetId, 1, 27)).toBeCloseTo(2, 12);
    expect(engine.getCellData(sheetId, 2, 27)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 27)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);

    engine.setCellInput(sheetId, 1, 1, "1");
    engine.setCellInput(sheetId, 2, 12, "10");
    engine.setCellInput(sheetId, 2, 14, "0.08");
    engine.setCellInput(sheetId, 2, 16, "0.08243215999999998");
    engine.setCellInput(sheetId, 2, 18, "0.1");

    expect(cellValue(engine, sheetId, 1, 22)).toBeCloseTo(-62.82541002081534, 12);
    expect(cellValue(engine, sheetId, 2, 24)).toBeCloseTo(-4.5, 12);
    expect(cellValue(engine, sheetId, 2, 25)).toBeCloseTo(0.08243215999999998, 12);
    expect(cellValue(engine, sheetId, 2, 26)).toBeCloseTo(0.08, 12);
    expect(cellValue(engine, sheetId, 2, 27)).toBeCloseTo(2, 12);
  });

  it("spills lifted information, math-special, and conversion helpers and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "2.5");
    engine.setCellInput(sheetId, 1, 0, "-1");
    engine.setCellInput(sheetId, 2, 0, "0");
    engine.setCellInput(sheetId, 3, 0, "oops");
    engine.setCellInput(sheetId, 0, 1, "0");
    engine.setCellInput(sheetId, 1, 1, "1");
    engine.setCellInput(sheetId, 2, 1, "-1");
    engine.setCellInput(sheetId, 3, 1, "oops");
    engine.setCellInput(sheetId, 0, 2, "255");
    engine.setCellInput(sheetId, 1, 2, "15");
    engine.setCellInput(sheetId, 2, 2, "16.9");
    engine.setCellInput(sheetId, 0, 3, "16");
    engine.setCellInput(sheetId, 1, 3, "2");
    engine.setCellInput(sheetId, 2, 3, "2");
    engine.setCellInput(sheetId, 0, 4, "0");
    engine.setCellInput(sheetId, 1, 4, "10");
    engine.setCellInput(sheetId, 2, 4, "0");
    engine.setCellInput(sheetId, 0, 5, "15");
    engine.setCellInput(sheetId, 1, 5, "255");
    engine.setCellInput(sheetId, 2, 5, "512");
    engine.setCellInput(sheetId, 0, 6, "8");
    engine.setCellInput(sheetId, 1, 6, "8");
    engine.setCellInput(sheetId, 2, 6, "2");
    engine.setCellInput(sheetId, 0, 8, "=ISEVEN(A1:A4)");
    engine.setCellInput(sheetId, 0, 9, "=ERF.PRECISE(B1:B4)");
    engine.setCellInput(sheetId, 0, 10, "=BASE(C1:C3,D1:D3,E1:E3)");
    engine.setCellInput(sheetId, 0, 11, "=DEC2BIN(F1:F3,G1:G3)");

    expect(cellValue(engine, sheetId, 0, 8)).toBe(true);
    expect(cellValue(engine, sheetId, 1, 8)).toBe(false);
    expect(cellValue(engine, sheetId, 2, 8)).toBe(true);
    expect(engine.getCellData(sheetId, 3, 8)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 8)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(engine.getCellData(sheetId, 0, 8)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(cellValue(engine, sheetId, 0, 9)).toBeCloseTo(0, 12);
    expect(cellValue(engine, sheetId, 1, 9)).toBeCloseTo(0.8427007929497149, 12);
    expect(cellValue(engine, sheetId, 2, 9)).toBeCloseTo(-0.8427007929497149, 12);
    expect(engine.getCellData(sheetId, 3, 9)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 9)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);

    expect(cellValue(engine, sheetId, 0, 10)).toBe("FF");
    expect(cellValue(engine, sheetId, 1, 10)).toBe("0000001111");
    expect(cellValue(engine, sheetId, 2, 10)).toBe("10000");

    expect(cellValue(engine, sheetId, 0, 11)).toBe("00001111");
    expect(cellValue(engine, sheetId, 1, 11)).toBe("11111111");
    expect(engine.getCellData(sheetId, 2, 11)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 11)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    engine.setCellInput(sheetId, 3, 0, "3");
    engine.setCellInput(sheetId, 3, 1, "2");
    engine.setCellInput(sheetId, 2, 2, "31");
    engine.setCellInput(sheetId, 2, 5, "31");
    engine.setCellInput(sheetId, 2, 6, "8");

    expect(cellValue(engine, sheetId, 3, 8)).toBe(false);
    expect(cellValue(engine, sheetId, 3, 9)).toBeCloseTo(0.9953222650189527, 12);
    expect(cellValue(engine, sheetId, 2, 10)).toBe("11111");
    expect(cellValue(engine, sheetId, 2, 11)).toBe("00011111");
  });

  it("spills lifted CONVERT results and recalculates after unit edits", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "68");
    engine.setCellInput(sheetId, 2, 0, "1");
    engine.setCellInput(sheetId, 3, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "km");
    engine.setCellInput(sheetId, 1, 1, "F");
    engine.setCellInput(sheetId, 2, 1, "bogus");
    engine.setCellInput(sheetId, 3, 1, "1");
    engine.setCellInput(sheetId, 0, 2, "m");
    engine.setCellInput(sheetId, 1, 2, "C");
    engine.setCellInput(sheetId, 2, 2, "m");
    engine.setCellInput(sheetId, 3, 2, "m");
    engine.setCellInput(sheetId, 0, 4, "=CONVERT(A1:A4,B1:B4,C1:C4)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(1000);
    expect(cellValue(engine, sheetId, 1, 4)).toBeCloseTo(20, 12);
    expect(engine.getCellData(sheetId, 2, 4)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 4)?.value as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(engine.getCellData(sheetId, 3, 4)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 4)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    engine.setCellInput(sheetId, 2, 1, "kg");
    engine.setCellInput(sheetId, 2, 2, "g");
    engine.setCellInput(sheetId, 3, 1, "mi");

    expect(cellValue(engine, sheetId, 2, 4)).toBe(1000);
    expect(cellValue(engine, sheetId, 3, 4)).toBeCloseTo(1609.344, 12);
  });

  it("spills lifted information predicates and error types with per-cell results", () => {
    engine.setCellInput(sheetId, 0, 0, "=TRUE");
    engine.setCellInput(sheetId, 1, 0, "hello");
    engine.setCellInput(sheetId, 2, 0, "=NA()");
    engine.setCellInput(sheetId, 3, 0, "=1/0");
    engine.setCellInput(sheetId, 0, 1, "=ISLOGICAL(A1:A4)");
    engine.setCellInput(sheetId, 0, 2, "=ISNONTEXT(A1:A4)");
    engine.setCellInput(sheetId, 0, 3, "=ERROR.TYPE(A1:A4)");

    expect(cellValue(engine, sheetId, 0, 1)).toBe(true);
    expect(cellValue(engine, sheetId, 1, 1)).toBe(false);
    expect(cellValue(engine, sheetId, 2, 1)).toBe(false);
    expect(cellValue(engine, sheetId, 3, 1)).toBe(false);
    expect(engine.getCellData(sheetId, 0, 1)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(cellValue(engine, sheetId, 0, 2)).toBe(true);
    expect(cellValue(engine, sheetId, 1, 2)).toBe(false);
    expect(cellValue(engine, sheetId, 2, 2)).toBe(true);
    expect(cellValue(engine, sheetId, 3, 2)).toBe(true);
    expect(engine.getCellData(sheetId, 0, 2)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(engine.getCellData(sheetId, 0, 3)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 0, 3)?.value as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(engine.getCellData(sheetId, 1, 3)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 3)?.value as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(cellValue(engine, sheetId, 2, 3)).toBe(7);
    expect(cellValue(engine, sheetId, 3, 3)).toBe(2);
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    engine.setCellInput(sheetId, 1, 0, "=TRUE");

    expect(cellValue(engine, sheetId, 1, 1)).toBe(true);
    expect(cellValue(engine, sheetId, 1, 2)).toBe(true);
    expect(engine.getCellData(sheetId, 1, 3)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 3)?.value as SpreadsheetError).type).toBe(ErrorType.NA);
  });

  it("spills lifted discrete math helpers and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "3");
    engine.setCellInput(sheetId, 1, 0, "-1");
    engine.setCellInput(sheetId, 2, 0, "4");
    engine.setCellInput(sheetId, 3, 0, "0.5");
    engine.setCellInput(sheetId, 0, 1, "1");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 2, 1, "1");
    engine.setCellInput(sheetId, 3, 1, "-1");
    engine.setCellInput(sheetId, 0, 2, "5");
    engine.setCellInput(sheetId, 1, 2, "7");
    engine.setCellInput(sheetId, 2, 2, "8");
    engine.setCellInput(sheetId, 0, 3, "3");
    engine.setCellInput(sheetId, 1, 3, "2");
    engine.setCellInput(sheetId, 2, 3, "-1");
    engine.setCellInput(sheetId, 0, 4, "1");
    engine.setCellInput(sheetId, 1, 4, "3");
    engine.setCellInput(sheetId, 2, 4, "5");
    engine.setCellInput(sheetId, 0, 5, "1");
    engine.setCellInput(sheetId, 1, 5, "4");
    engine.setCellInput(sheetId, 2, 5, "4");
    engine.setCellInput(sheetId, 0, 7, "=EVEN(A1:A4)");
    engine.setCellInput(sheetId, 0, 8, "=FACT(A1:A4)");
    engine.setCellInput(sheetId, 0, 9, "=COMBIN(A1:A4,B1:B4)");
    engine.setCellInput(sheetId, 0, 10, "=BITAND(C1:C3,D1:D3)");
    engine.setCellInput(sheetId, 0, 11, "=DELTA(E1:E3,F1:F3)");

    expect(cellValue(engine, sheetId, 0, 7)).toBe(4);
    expect(cellValue(engine, sheetId, 1, 7)).toBe(-2);
    expect(cellValue(engine, sheetId, 2, 7)).toBe(4);
    expect(cellValue(engine, sheetId, 3, 7)).toBe(2);
    expect(engine.getCellData(sheetId, 0, 7)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(cellValue(engine, sheetId, 0, 8)).toBe(6);
    expect(engine.getCellData(sheetId, 1, 8)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 8)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(cellValue(engine, sheetId, 2, 8)).toBe(24);
    expect(cellValue(engine, sheetId, 3, 8)).toBe(1);

    expect(cellValue(engine, sheetId, 0, 9)).toBe(3);
    expect(engine.getCellData(sheetId, 1, 9)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 9)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(cellValue(engine, sheetId, 2, 9)).toBe(4);
    expect(engine.getCellData(sheetId, 3, 9)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 3, 9)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    expect(cellValue(engine, sheetId, 0, 10)).toBe(1);
    expect(cellValue(engine, sheetId, 1, 10)).toBe(2);
    expect(engine.getCellData(sheetId, 2, 10)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 10)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    expect(cellValue(engine, sheetId, 0, 11)).toBe(1);
    expect(cellValue(engine, sheetId, 1, 11)).toBe(0);
    expect(cellValue(engine, sheetId, 2, 11)).toBe(0);

    engine.setCellInput(sheetId, 1, 0, "5");
    engine.setCellInput(sheetId, 3, 1, "0");
    engine.setCellInput(sheetId, 2, 3, "4");
    engine.setCellInput(sheetId, 1, 5, "3");

    expect(cellValue(engine, sheetId, 1, 7)).toBe(6);
    expect(cellValue(engine, sheetId, 1, 8)).toBe(120);
    expect(cellValue(engine, sheetId, 3, 9)).toBe(1);
    expect(cellValue(engine, sheetId, 2, 10)).toBe(0);
    expect(cellValue(engine, sheetId, 1, 11)).toBe(1);
  });

  it("spills lifted date helpers and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "2024");
    engine.setCellInput(sheetId, 1, 0, "2024");
    engine.setCellInput(sheetId, 2, 0, "-1");
    engine.setCellInput(sheetId, 0, 1, "1");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 2, 1, "1");
    engine.setCellInput(sheetId, 0, 2, "2");
    engine.setCellInput(sheetId, 1, 2, "29");
    engine.setCellInput(sheetId, 2, 2, "1");
    engine.setCellInput(sheetId, 0, 3, "2024-01-02 13:04:05");
    engine.setCellInput(sheetId, 1, 3, "2024-01-03 00:30:00");
    engine.setCellInput(sheetId, 2, 3, "bad");
    engine.setCellInput(sheetId, 0, 4, `${buildDateSerial(2024, 1, 1)}`);
    engine.setCellInput(sheetId, 1, 4, `${buildDateSerial(2024, 1, 2)}`);
    engine.setCellInput(sheetId, 2, 4, `${buildDateSerial(2024, 1, 3)}`);
    engine.setCellInput(sheetId, 0, 5, "1");
    engine.setCellInput(sheetId, 1, 5, "2");
    engine.setCellInput(sheetId, 2, 5, "3");
    engine.setCellInput(sheetId, 0, 6, `${buildDateSerial(2024, 1, 1)}`);
    engine.setCellInput(sheetId, 1, 6, `${buildDateSerial(2024, 1, 10)}`);
    engine.setCellInput(sheetId, 2, 6, `${buildDateSerial(2024, 1, 1)}`);
    engine.setCellInput(sheetId, 0, 7, "5");
    engine.setCellInput(sheetId, 1, 7, "-5");
    engine.setCellInput(sheetId, 2, 7, "5");
    engine.setCellInput(sheetId, 0, 8, "1");
    engine.setCellInput(sheetId, 1, 8, "11");
    engine.setCellInput(sheetId, 2, 8, '="0000011"');
    engine.setCellInput(sheetId, 0, 9, `${buildDateSerial(2024, 1, 3)}`);
    engine.setCellInput(sheetId, 1, 9, `${buildDateSerial(2024, 1, 8)}`);
    engine.setCellInput(sheetId, 0, 10, `${buildDateSerial(2012, 1, 1)}`);
    engine.setCellInput(sheetId, 1, 10, `${buildDateSerial(2024, 1, 1)}`);
    engine.setCellInput(sheetId, 2, 10, `${buildDateSerial(2024, 1, 31)}`);
    engine.setCellInput(sheetId, 0, 11, `${buildDateSerial(2012, 7, 30)}`);
    engine.setCellInput(sheetId, 1, 11, `${buildDateSerial(2024, 1, 10)}`);
    engine.setCellInput(sheetId, 2, 11, `${buildDateSerial(2024, 2, 29)}`);
    engine.setCellInput(sheetId, 0, 12, "0");
    engine.setCellInput(sheetId, 1, 12, "1");
    engine.setCellInput(sheetId, 2, 12, "4");
    engine.setCellInput(sheetId, 0, 13, "0");
    engine.setCellInput(sheetId, 1, 13, "1655906710");
    engine.setCellInput(sheetId, 2, 13, "1655906568893");
    engine.setCellInput(sheetId, 0, 14, "2");
    engine.setCellInput(sheetId, 1, 14, "1");
    engine.setCellInput(sheetId, 2, 14, "2");
    engine.setCellInput(sheetId, 0, 16, "=DATE(A1:A3,B1:B3,C1:C3)");
    engine.setCellInput(sheetId, 0, 17, "=HOUR(D1:D3)");
    engine.setCellInput(sheetId, 0, 18, "=WEEKDAY(E1:E3,F1:F3)");
    engine.setCellInput(sheetId, 0, 19, "=WORKDAY.INTL(G1:G3,H1:H3,I1:I3,J1:J2)");
    engine.setCellInput(sheetId, 0, 20, "=YEARFRAC(K1:K3,L1:L3,M1:M3)");
    engine.setCellInput(sheetId, 0, 21, "=EPOCHTODATE(N1:N3,O1:O3)");

    expect(cellValue(engine, sheetId, 0, 16)).toBe(buildDateSerial(2024, 1, 2));
    expect(cellValue(engine, sheetId, 1, 16)).toBe(buildDateSerial(2024, 2, 29));
    expect(engine.getCellData(sheetId, 2, 16)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 16)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(engine.getCellData(sheetId, 0, 16)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(cellValue(engine, sheetId, 0, 17)).toBe(13);
    expect(cellValue(engine, sheetId, 1, 17)).toBe(0);
    expect(engine.getCellData(sheetId, 2, 17)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 17)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);

    expect(cellValue(engine, sheetId, 0, 18)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 18)).toBe(2);
    expect(cellValue(engine, sheetId, 2, 18)).toBe(2);

    expect(cellValue(engine, sheetId, 0, 19)).toBe(buildDateSerial(2024, 1, 10));
    expect(cellValue(engine, sheetId, 1, 19)).toBe(buildDateSerial(2024, 1, 2));
    expect(cellValue(engine, sheetId, 2, 19)).toBe(buildDateSerial(2024, 1, 10));

    expect(cellValue(engine, sheetId, 0, 20)).toBeCloseTo(0.5805555556, 10);
    expect(cellValue(engine, sheetId, 1, 20)).toBeCloseTo(9 / 366, 10);
    expect(cellValue(engine, sheetId, 2, 20)).toBeCloseTo(29 / 360, 10);

    expect(cellValue(engine, sheetId, 0, 21)).toBe(buildDateSerial(1970, 1, 1));
    expect(cellValue(engine, sheetId, 1, 21)).toBeCloseTo(
      buildDateSerial(2022, 6, 22) + (((14 * 3600) + (5 * 60) + 10) / (24 * 60 * 60)),
      10,
    );
    expect(cellValue(engine, sheetId, 2, 21)).toBeCloseTo(
      buildDateSerial(2022, 6, 22) + (((14 * 3600) + (2 * 60) + 48.893) / (24 * 60 * 60)),
      10,
    );

    engine.setCellInput(sheetId, 2, 0, "2024");
    engine.setCellInput(sheetId, 2, 2, "15");
    engine.setCellInput(sheetId, 2, 3, "2024-01-04 05:06:07");
    engine.setCellInput(sheetId, 2, 5, "2");
    engine.setCellInput(sheetId, 2, 7, "4");
    engine.setCellInput(sheetId, 1, 12, "3");
    engine.setCellInput(sheetId, 2, 13, "0");

    expect(cellValue(engine, sheetId, 2, 16)).toBe(buildDateSerial(2024, 1, 15));
    expect(cellValue(engine, sheetId, 2, 17)).toBe(5);
    expect(cellValue(engine, sheetId, 2, 18)).toBe(3);
    expect(cellValue(engine, sheetId, 2, 19)).toBe(buildDateSerial(2024, 1, 9));
    expect(cellValue(engine, sheetId, 1, 20)).toBeCloseTo(9 / 365, 10);
    expect(cellValue(engine, sheetId, 2, 21)).toBe(buildDateSerial(1970, 1, 1));
  });

  it("spills lifted statistical selector helpers and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 3, 0, "4");
    engine.setCellInput(sheetId, 4, 0, "5");
    engine.setCellInput(sheetId, 0, 1, "0.25");
    engine.setCellInput(sheetId, 1, 1, "0.5");
    engine.setCellInput(sheetId, 2, 1, "0.75");
    engine.setCellInput(sheetId, 0, 2, "1");
    engine.setCellInput(sheetId, 1, 2, "3");
    engine.setCellInput(sheetId, 2, 2, "5");
    engine.setCellInput(sheetId, 0, 3, "1");
    engine.setCellInput(sheetId, 1, 3, "3");
    engine.setCellInput(sheetId, 2, 3, "5");
    engine.setCellInput(sheetId, 0, 4, "3");
    engine.setCellInput(sheetId, 1, 4, "3");
    engine.setCellInput(sheetId, 2, 4, "3");
    engine.setCellInput(sheetId, 0, 5, "2");
    engine.setCellInput(sheetId, 1, 5, "0");
    engine.setCellInput(sheetId, 2, 5, "1");
    engine.setCellInput(sheetId, 0, 6, "3");
    engine.setCellInput(sheetId, 1, 6, "3");
    engine.setCellInput(sheetId, 2, 6, "3");
    engine.setCellInput(sheetId, 0, 7, "2");
    engine.setCellInput(sheetId, 1, 7, "0");
    engine.setCellInput(sheetId, 2, 7, "1");
    engine.setCellInput(sheetId, 0, 8, "0.2");
    engine.setCellInput(sheetId, 1, 8, "0.4");
    engine.setCellInput(sheetId, 2, 8, "1");
    engine.setCellInput(sheetId, 0, 9, "5");
    engine.setCellInput(sheetId, 1, 9, "4");
    engine.setCellInput(sheetId, 2, 9, "2");
    engine.setCellInput(sheetId, 3, 9, "2");
    engine.setCellInput(sheetId, 4, 9, "1");
    engine.setCellInput(sheetId, 0, 10, "2");
    engine.setCellInput(sheetId, 1, 10, "2");
    engine.setCellInput(sheetId, 0, 11, "0");
    engine.setCellInput(sheetId, 1, 11, "1");
    engine.setCellInput(sheetId, 0, 12, "0.2");
    engine.setCellInput(sheetId, 1, 12, "oops");
    engine.setCellInput(sheetId, 2, 12, "0.4");
    engine.setCellInput(sheetId, 0, 13, "=PERCENTILE.INC(A1:A5,B1:B3)");
    engine.setCellInput(sheetId, 0, 18, "=PERCENTILE.EXC(A1:A5,B1:B3)");
    engine.setCellInput(sheetId, 0, 14, "=LARGE(A1:A5,C1:C3)");
    engine.setCellInput(sheetId, 0, 15, "=STANDARDIZE(D1:D3,E1:E3,F1:F3)");
    engine.setCellInput(sheetId, 0, 16, "=TRIMMEAN(A1:A5,I1:I3)");
    engine.setCellInput(sheetId, 0, 17, "=RANK.AVG(K1:K2,J1:J5,L1:L2)");
    engine.setCellInput(sheetId, 0, 19, "=TRIMMEAN(A1:A5,M1:M3)");
    engine.setCellInput(sheetId, 0, 20, "=RANK.EQ(K1:K2,J1:J5,L1:L2)");

    expect(cellValue(engine, sheetId, 0, 13)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 13)).toBe(3);
    expect(cellValue(engine, sheetId, 2, 13)).toBe(4);
    expect(engine.getCellData(sheetId, 0, 13)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(cellValue(engine, sheetId, 0, 18)).toBe(1.5);
    expect(cellValue(engine, sheetId, 1, 18)).toBe(3);
    expect(cellValue(engine, sheetId, 2, 18)).toBe(4.5);
    expect(engine.getCellData(sheetId, 0, 18)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(cellValue(engine, sheetId, 0, 14)).toBe(5);
    expect(cellValue(engine, sheetId, 1, 14)).toBe(3);
    expect(cellValue(engine, sheetId, 2, 14)).toBe(1);

    expect(cellValue(engine, sheetId, 0, 15)).toBe(-1);
    expect(engine.getCellData(sheetId, 1, 15)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 15)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(cellValue(engine, sheetId, 2, 15)).toBe(2);

    expect(cellValue(engine, sheetId, 0, 16)).toBe(3);
    expect(cellValue(engine, sheetId, 1, 16)).toBe(3);
    expect(engine.getCellData(sheetId, 2, 16)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 16)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);

    expect(cellValue(engine, sheetId, 0, 17)).toBe(3.5);
    expect(cellValue(engine, sheetId, 1, 17)).toBe(2.5);

    expect(cellValue(engine, sheetId, 0, 19)).toBe(3);
    expect(engine.getCellData(sheetId, 1, 19)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 19)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(cellValue(engine, sheetId, 2, 19)).toBe(3);

    expect(cellValue(engine, sheetId, 0, 20)).toBe(3);
    expect(cellValue(engine, sheetId, 1, 20)).toBe(2);

    engine.setCellInput(sheetId, 4, 0, "9");
    engine.setCellInput(sheetId, 2, 1, "1");
    engine.setCellInput(sheetId, 2, 2, "4");
    engine.setCellInput(sheetId, 2, 5, "2");
    engine.setCellInput(sheetId, 2, 8, "0.4");
    engine.setCellInput(sheetId, 1, 10, "4");

    expect(cellValue(engine, sheetId, 2, 13)).toBe(9);
    expect(cellValue(engine, sheetId, 0, 18)).toBe(1.5);
    expect(cellValue(engine, sheetId, 1, 18)).toBe(3);
    expect(engine.getCellData(sheetId, 2, 18)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 18)?.value as SpreadsheetError).type).toBe(ErrorType.NUM);
    expect(cellValue(engine, sheetId, 2, 14)).toBe(2);
    expect(cellValue(engine, sheetId, 2, 15)).toBe(1);
    expect(cellValue(engine, sheetId, 2, 16)).toBe(3);
    expect(cellValue(engine, sheetId, 1, 17)).toBe(4);
    expect(cellValue(engine, sheetId, 0, 19)).toBe(3.8);
    expect(engine.getCellData(sheetId, 1, 19)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 1, 19)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(cellValue(engine, sheetId, 2, 19)).toBe(3);
    expect(cellValue(engine, sheetId, 0, 20)).toBe(3);
    expect(cellValue(engine, sheetId, 1, 20)).toBe(4);
  });

  it("spills lifted VALUE results and preserves per-cell parse errors", () => {
    engine.setCellInput(sheetId, 0, 0, "1.5");
    engine.setCellInput(sheetId, 1, 0, "2024-01-02 15:04:05");
    engine.setCellInput(sheetId, 2, 0, "oops");
    engine.setCellInput(sheetId, 0, 3, "=VALUE(A1:A3)");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(1.5);
    expect(cellValue(engine, sheetId, 1, 3)).toBeCloseTo(
      buildDateSerial(2024, 1, 2) + buildTimeSerial(15, 4, 5),
    );
    expect(engine.getCellData(sheetId, 2, 3)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 3)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });
  });

  it("spills lifted NUMBERVALUE defaults and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "1.5");
    engine.setCellInput(sheetId, 1, 0, "2,500.25");
    engine.setCellInput(sheetId, 2, 0, "oops");
    engine.setCellInput(sheetId, 0, 3, "=NUMBERVALUE(A1:A3)");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(1.5);
    expect(cellValue(engine, sheetId, 1, 3)).toBe(2500.25);
    expect(engine.getCellData(sheetId, 2, 3)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 3)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    engine.setCellInput(sheetId, 2, 0, "3,250.5");

    expect(cellValue(engine, sheetId, 2, 3)).toBe(3250.5);
  });

  it("spills lifted SERIESSUM and NUMBERVALUE results and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "2");
    engine.setCellInput(sheetId, 1, 0, "3");
    engine.setCellInput(sheetId, 2, 0, "4");
    engine.setCellInput(sheetId, 0, 1, "0");
    engine.setCellInput(sheetId, 1, 1, "1");
    engine.setCellInput(sheetId, 2, 1, "0");
    engine.setCellInput(sheetId, 0, 2, "1");
    engine.setCellInput(sheetId, 1, 2, "2");
    engine.setCellInput(sheetId, 2, 2, "1");
    engine.setCellInput(sheetId, 0, 3, "1");
    engine.setCellInput(sheetId, 0, 4, "2");
    engine.setCellInput(sheetId, 0, 5, "1,5");
    engine.setCellInput(sheetId, 1, 5, "2.500,25");
    engine.setCellInput(sheetId, 2, 5, "3|250~5");
    engine.setCellInput(sheetId, 0, 6, ",");
    engine.setCellInput(sheetId, 1, 6, ",");
    engine.setCellInput(sheetId, 2, 6, "~");
    engine.setCellInput(sheetId, 0, 7, ".");
    engine.setCellInput(sheetId, 1, 7, ".");
    engine.setCellInput(sheetId, 2, 7, "|");

    engine.setCellInput(sheetId, 0, 8, "=SERIESSUM(A1:A3,B1:B3,C1:C3,D1:E1)");
    engine.setCellInput(sheetId, 0, 9, "=NUMBERVALUE(F1:F3,G1:G3,H1:H3)");

    expect(cellValue(engine, sheetId, 0, 8)).toBe(5);
    expect(cellValue(engine, sheetId, 1, 8)).toBe(57);
    expect(cellValue(engine, sheetId, 2, 8)).toBe(9);
    expect(engine.getCellData(sheetId, 0, 8)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(cellValue(engine, sheetId, 0, 9)).toBe(1.5);
    expect(cellValue(engine, sheetId, 1, 9)).toBe(2500.25);
    expect(cellValue(engine, sheetId, 2, 9)).toBe(3250.5);
    expect(engine.getCellData(sheetId, 0, 9)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    engine.setCellInput(sheetId, 1, 1, "0");
    engine.setCellInput(sheetId, 2, 7, "~");

    expect(cellValue(engine, sheetId, 1, 8)).toBe(19);
    expect(engine.getCellData(sheetId, 2, 9)?.value).toBeInstanceOf(SpreadsheetError);
    expect((engine.getCellData(sheetId, 2, 9)?.value as SpreadsheetError).type).toBe(ErrorType.VALUE);
  });

  it("spills lifted lookup selector helpers and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "15");
    engine.setCellInput(sheetId, 1, 0, "20");
    engine.setCellInput(sheetId, 2, 0, "35");
    engine.setCellInput(sheetId, 0, 1, "1");
    engine.setCellInput(sheetId, 1, 1, "0");
    engine.setCellInput(sheetId, 2, 1, "1");
    engine.setCellInput(sheetId, 0, 3, "10");
    engine.setCellInput(sheetId, 1, 3, "20");
    engine.setCellInput(sheetId, 2, 3, "30");
    engine.setCellInput(sheetId, 3, 3, "40");
    engine.setCellInput(sheetId, 4, 3, "50");

    engine.setCellInput(sheetId, 4, 0, "bananas");
    engine.setCellInput(sheetId, 5, 0, "bananas");
    engine.setCellInput(sheetId, 4, 1, "0");
    engine.setCellInput(sheetId, 5, 1, "0");
    engine.setCellInput(sheetId, 4, 2, "1");
    engine.setCellInput(sheetId, 5, 2, "-1");
    engine.setCellInput(sheetId, 4, 4, "apples");
    engine.setCellInput(sheetId, 5, 4, "bananas");
    engine.setCellInput(sheetId, 6, 4, "bananas");
    engine.setCellInput(sheetId, 7, 4, "carrots");

    engine.setCellInput(sheetId, 7, 0, "10");
    engine.setCellInput(sheetId, 8, 0, "35");
    engine.setCellInput(sheetId, 9, 0, "40");
    engine.setCellInput(sheetId, 7, 1, "2");
    engine.setCellInput(sheetId, 8, 1, "2");
    engine.setCellInput(sheetId, 9, 1, "1");
    engine.setCellInput(sheetId, 7, 2, "FALSE");
    engine.setCellInput(sheetId, 8, 2, "TRUE");
    engine.setCellInput(sheetId, 9, 2, "FALSE");
    engine.setCellInput(sheetId, 9, 4, "10");
    engine.setCellInput(sheetId, 9, 5, "100");
    engine.setCellInput(sheetId, 10, 4, "20");
    engine.setCellInput(sheetId, 10, 5, "200");
    engine.setCellInput(sheetId, 11, 4, "30");
    engine.setCellInput(sheetId, 11, 5, "300");
    engine.setCellInput(sheetId, 12, 4, "40");
    engine.setCellInput(sheetId, 12, 5, "400");
    engine.setCellInput(sheetId, 13, 4, "50");
    engine.setCellInput(sheetId, 13, 5, "500");

    engine.setCellInput(sheetId, 11, 0, "10");
    engine.setCellInput(sheetId, 12, 0, "35");
    engine.setCellInput(sheetId, 13, 0, "40");
    engine.setCellInput(sheetId, 11, 1, "2");
    engine.setCellInput(sheetId, 12, 1, "2");
    engine.setCellInput(sheetId, 13, 1, "1");
    engine.setCellInput(sheetId, 11, 2, "FALSE");
    engine.setCellInput(sheetId, 12, 2, "TRUE");
    engine.setCellInput(sheetId, 13, 2, "FALSE");
    engine.setCellInput(sheetId, 6, 5, "10");
    engine.setCellInput(sheetId, 6, 6, "20");
    engine.setCellInput(sheetId, 6, 7, "30");
    engine.setCellInput(sheetId, 6, 8, "40");
    engine.setCellInput(sheetId, 6, 9, "50");
    engine.setCellInput(sheetId, 7, 5, "100");
    engine.setCellInput(sheetId, 7, 6, "200");
    engine.setCellInput(sheetId, 7, 7, "300");
    engine.setCellInput(sheetId, 7, 8, "400");
    engine.setCellInput(sheetId, 7, 9, "500");

    engine.setCellInput(sheetId, 15, 0, "1");
    engine.setCellInput(sheetId, 16, 0, "2");
    engine.setCellInput(sheetId, 17, 0, "3");
    engine.setCellInput(sheetId, 15, 1, "1");
    engine.setCellInput(sheetId, 16, 1, "2");
    engine.setCellInput(sheetId, 17, 1, "3");
    engine.setCellInput(sheetId, 15, 2, "1");
    engine.setCellInput(sheetId, 16, 2, "4");
    engine.setCellInput(sheetId, 17, 2, "2");
    engine.setCellInput(sheetId, 15, 3, "TRUE");
    engine.setCellInput(sheetId, 16, 3, "TRUE");
    engine.setCellInput(sheetId, 17, 3, "FALSE");
    engine.setCellInput(sheetId, 15, 4, "Sheet One");
    engine.setCellInput(sheetId, 16, 4, "Sheet2");
    engine.setCellInput(sheetId, 17, 4, "Main");

    engine.setCellInput(sheetId, 0, 6, "=MATCH(A1:A3,D1:D5,B1:B3)");
    engine.setCellInput(sheetId, 4, 7, "=XMATCH(A5:A6,E5:E8,B5:B6,C5:C6)");
    engine.setCellInput(sheetId, 8, 7, "=VLOOKUP(A8:A10,E10:F14,B8:B10,C8:C10)");
    engine.setCellInput(sheetId, 8, 8, "=VLOOKUP(A8:A10,E10:F14,B8:B10)");
    engine.setCellInput(sheetId, 11, 9, "=HLOOKUP(A12:A14,F7:J8,B12:B14,C12:C14)");
    engine.setCellInput(sheetId, 11, 10, "=HLOOKUP(A12:A14,F7:J8,B12:B14)");
    engine.setCellInput(sheetId, 15, 6, "=ADDRESS(A16:A18,B16:B18,C16:C18,D16:D18,E16:E18)");
    engine.setCellInput(sheetId, 15, 7, "=ADDRESS(A16:A18,B16:B18)");

    expect(cellValue(engine, sheetId, 0, 6)).toBe(1);
    expect(cellValue(engine, sheetId, 1, 6)).toBe(2);
    expect(cellValue(engine, sheetId, 2, 6)).toBe(3);
    expect(engine.getCellData(sheetId, 0, 6)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(cellValue(engine, sheetId, 4, 7)).toBe(2);
    expect(cellValue(engine, sheetId, 5, 7)).toBe(3);
    expect(cellValue(engine, sheetId, 8, 7)).toBe(100);
    expect(cellValue(engine, sheetId, 9, 7)).toBe(300);
    expect(cellValue(engine, sheetId, 10, 7)).toBe(40);
    expect(cellValue(engine, sheetId, 8, 8)).toBe(100);
    expect(cellValue(engine, sheetId, 9, 8)).toBe(300);
    expect(cellValue(engine, sheetId, 10, 8)).toBe(40);
    expect(cellValue(engine, sheetId, 11, 9)).toBe(100);
    expect(cellValue(engine, sheetId, 12, 9)).toBe(300);
    expect(cellValue(engine, sheetId, 13, 9)).toBe(40);
    expect(cellValue(engine, sheetId, 11, 10)).toBe(100);
    expect(cellValue(engine, sheetId, 12, 10)).toBe(300);
    expect(cellValue(engine, sheetId, 13, 10)).toBe(40);
    expect(cellValue(engine, sheetId, 15, 6)).toBe("'Sheet One'!$A$1");
    expect(cellValue(engine, sheetId, 16, 6)).toBe("Sheet2!B2");
    expect(cellValue(engine, sheetId, 17, 6)).toBe("Main!R3C[3]");
    expect(cellValue(engine, sheetId, 15, 7)).toBe("$A$1");
    expect(cellValue(engine, sheetId, 16, 7)).toBe("$B$2");
    expect(cellValue(engine, sheetId, 17, 7)).toBe("$C$3");

    engine.setCellInput(sheetId, 2, 0, "42");
    engine.setCellInput(sheetId, 4, 2, "-1");
    engine.setCellInput(sheetId, 9, 1, "2");
    engine.setCellInput(sheetId, 13, 1, "2");
    engine.setCellInput(sheetId, 17, 3, "TRUE");

    expect(cellValue(engine, sheetId, 2, 6)).toBe(4);
    expect(cellValue(engine, sheetId, 4, 7)).toBe(3);
    expect(cellValue(engine, sheetId, 10, 7)).toBe(400);
    expect(cellValue(engine, sheetId, 13, 9)).toBe(400);
    expect(cellValue(engine, sheetId, 17, 6)).toBe("Main!C$3");
  });

  it("spills XMATCH results with default search settings and recalculates after edits", () => {
    engine.setCellInput(sheetId, 0, 0, "bananas");
    engine.setCellInput(sheetId, 1, 0, "carrots");
    engine.setCellInput(sheetId, 0, 3, "apples");
    engine.setCellInput(sheetId, 1, 3, "bananas");
    engine.setCellInput(sheetId, 2, 3, "bananas");
    engine.setCellInput(sheetId, 3, 3, "carrots");
    engine.setCellInput(sheetId, 0, 6, "=XMATCH(A1:A2,D1:D4)");

    expect(cellValue(engine, sheetId, 0, 6)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 6)).toBe(4);
    expect(engine.getCellData(sheetId, 0, 6)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 2,
    });

    engine.setCellInput(sheetId, 0, 3, "bananas");

    expect(cellValue(engine, sheetId, 0, 6)).toBe(1);
    expect(cellValue(engine, sheetId, 1, 6)).toBe(4);
  });

  it("recalculates formulas that reference a spill child before the spill exists", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 1, 1, "20");
    engine.setCellInput(sheetId, 2, 1, "30");
    engine.setCellInput(sheetId, 0, 4, "=D3+1");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(1);

    engine.setCellInput(sheetId, 0, 3, "=INDEX(A1:B3,0,2)");

    expect(cellValue(engine, sheetId, 2, 3)).toBe(30);
    expect(cellValue(engine, sheetId, 0, 4)).toBe(31);
  });

  it("spills TAKE results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");
    engine.setCellInput(sheetId, 2, 0, "7");
    engine.setCellInput(sheetId, 2, 1, "8");
    engine.setCellInput(sheetId, 2, 2, "9");

    engine.setCellInput(sheetId, 0, 4, "=TAKE(A1:C3,2)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 0, 5)).toBe(2);
    expect(cellValue(engine, sheetId, 0, 6)).toBe(3);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(4);
    expect(cellValue(engine, sheetId, 1, 5)).toBe(5);
    expect(cellValue(engine, sheetId, 1, 6)).toBe(6);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
    expect(engine.getCellData(sheetId, 1, 6)?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 4 },
    });
  });

  it("spills SEQUENCE results from the formula anchor and resizes with omitted rows", () => {
    engine.setCellInput(sheetId, 0, 4, "=SEQUENCE(2,3,10,5)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(10);
    expect(cellValue(engine, sheetId, 0, 5)).toBe(15);
    expect(cellValue(engine, sheetId, 0, 6)).toBe(20);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(25);
    expect(cellValue(engine, sheetId, 1, 5)).toBe(30);
    expect(cellValue(engine, sheetId, 1, 6)).toBe(35);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });

    engine.setCellInput(sheetId, 0, 4, "=SEQUENCE(,4,,2)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 0, 5)).toBe(3);
    expect(cellValue(engine, sheetId, 0, 6)).toBe(5);
    expect(cellValue(engine, sheetId, 0, 7)).toBe(7);
    expect(engine.getCellData(sheetId, 1, 4)).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 5)).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 6)).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 4,
      height: 1,
    });
  });

  it("spills TRANSPOSE results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");

    engine.setCellInput(sheetId, 0, 4, "=TRANSPOSE(A1:C2)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 0, 5)).toBe(4);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 5)).toBe(5);
    expect(cellValue(engine, sheetId, 2, 4)).toBe(3);
    expect(cellValue(engine, sheetId, 2, 5)).toBe(6);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
    expect(engine.getCellData(sheetId, 2, 5)?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 4 },
    });
  });

  it("spills HSTACK results from the formula anchor and pads shorter inputs with #N/A", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 1, 0, "3");
    engine.setCellInput(sheetId, 1, 1, "4");
    engine.setCellInput(sheetId, 2, 0, "5");
    engine.setCellInput(sheetId, 2, 1, "6");
    engine.setCellInput(sheetId, 0, 3, "10");
    engine.setCellInput(sheetId, 0, 4, "20");
    engine.setCellInput(sheetId, 1, 3, "30");
    engine.setCellInput(sheetId, 1, 4, "40");
    engine.setCellInput(sheetId, 0, 6, "100");

    engine.setCellInput(sheetId, 4, 0, "=HSTACK(A1:B3,D1:E2,G1)");

    expect(cellValue(engine, sheetId, 4, 0)).toBe(1);
    expect(cellValue(engine, sheetId, 4, 1)).toBe(2);
    expect(cellValue(engine, sheetId, 4, 2)).toBe(10);
    expect(cellValue(engine, sheetId, 4, 3)).toBe(20);
    expect(cellValue(engine, sheetId, 4, 4)).toBe(100);
    expect(cellValue(engine, sheetId, 5, 0)).toBe(3);
    expect(cellValue(engine, sheetId, 5, 1)).toBe(4);
    expect(cellValue(engine, sheetId, 5, 2)).toBe(30);
    expect(cellValue(engine, sheetId, 5, 3)).toBe(40);
    expect(cellValue(engine, sheetId, 6, 0)).toBe(5);
    expect(cellValue(engine, sheetId, 6, 1)).toBe(6);
    expect(cellValue(engine, sheetId, 5, 4)).toBeInstanceOf(SpreadsheetError);
    expect((cellValue(engine, sheetId, 5, 4) as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(cellValue(engine, sheetId, 6, 2)).toBeInstanceOf(SpreadsheetError);
    expect((cellValue(engine, sheetId, 6, 2) as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(cellValue(engine, sheetId, 6, 3)).toBeInstanceOf(SpreadsheetError);
    expect((cellValue(engine, sheetId, 6, 3) as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(cellValue(engine, sheetId, 6, 4)).toBeInstanceOf(SpreadsheetError);
    expect((cellValue(engine, sheetId, 6, 4) as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(engine.getCellData(sheetId, 4, 0)?.spill).toEqual({
      kind: "anchor",
      width: 5,
      height: 3,
    });
    expect(engine.getCellData(sheetId, 6, 4)?.spill).toEqual({
      kind: "child",
      anchor: { row: 4, col: 0 },
    });
  });

  it("spills VSTACK results from the formula anchor and pads narrower inputs with #N/A", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 1, 0, "3");
    engine.setCellInput(sheetId, 1, 1, "4");
    engine.setCellInput(sheetId, 2, 0, "5");
    engine.setCellInput(sheetId, 2, 1, "6");
    engine.setCellInput(sheetId, 0, 3, "10");
    engine.setCellInput(sheetId, 0, 4, "20");
    engine.setCellInput(sheetId, 0, 5, "30");
    engine.setCellInput(sheetId, 1, 3, "40");
    engine.setCellInput(sheetId, 1, 4, "50");
    engine.setCellInput(sheetId, 1, 5, "60");
    engine.setCellInput(sheetId, 0, 7, "100");

    engine.setCellInput(sheetId, 4, 0, "=VSTACK(A1:B3,D1:F2,H1)");

    expect(cellValue(engine, sheetId, 4, 0)).toBe(1);
    expect(cellValue(engine, sheetId, 4, 1)).toBe(2);
    expect(cellValue(engine, sheetId, 5, 0)).toBe(3);
    expect(cellValue(engine, sheetId, 5, 1)).toBe(4);
    expect(cellValue(engine, sheetId, 6, 0)).toBe(5);
    expect(cellValue(engine, sheetId, 6, 1)).toBe(6);
    expect(cellValue(engine, sheetId, 7, 0)).toBe(10);
    expect(cellValue(engine, sheetId, 7, 1)).toBe(20);
    expect(cellValue(engine, sheetId, 7, 2)).toBe(30);
    expect(cellValue(engine, sheetId, 8, 0)).toBe(40);
    expect(cellValue(engine, sheetId, 8, 1)).toBe(50);
    expect(cellValue(engine, sheetId, 8, 2)).toBe(60);
    expect(cellValue(engine, sheetId, 9, 0)).toBe(100);
    expect(cellValue(engine, sheetId, 4, 2)).toBeInstanceOf(SpreadsheetError);
    expect((cellValue(engine, sheetId, 4, 2) as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(cellValue(engine, sheetId, 5, 2)).toBeInstanceOf(SpreadsheetError);
    expect((cellValue(engine, sheetId, 5, 2) as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(cellValue(engine, sheetId, 6, 2)).toBeInstanceOf(SpreadsheetError);
    expect((cellValue(engine, sheetId, 6, 2) as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(cellValue(engine, sheetId, 9, 1)).toBeInstanceOf(SpreadsheetError);
    expect((cellValue(engine, sheetId, 9, 1) as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(cellValue(engine, sheetId, 9, 2)).toBeInstanceOf(SpreadsheetError);
    expect((cellValue(engine, sheetId, 9, 2) as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(engine.getCellData(sheetId, 4, 0)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 6,
    });
    expect(engine.getCellData(sheetId, 9, 2)?.spill).toEqual({
      kind: "child",
      anchor: { row: 4, col: 0 },
    });
  });

  it("spills TOCOL results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");

    engine.setCellInput(sheetId, 0, 4, "=TOCOL(A1:C2)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 2, 4)).toBe(3);
    expect(cellValue(engine, sheetId, 3, 4)).toBe(4);
    expect(cellValue(engine, sheetId, 4, 4)).toBe(5);
    expect(cellValue(engine, sheetId, 5, 4)).toBe(6);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 6,
    });
    expect(engine.getCellData(sheetId, 5, 4)?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 4 },
    });
  });

  it("spills TOROW results from the formula anchor with ignore and column-scan options", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "=NA()");
    engine.setCellInput(sheetId, 1, 2, "6");

    engine.setCellInput(sheetId, 4, 0, "=TOROW(A1:C2,3,TRUE)");

    expect(cellValue(engine, sheetId, 4, 0)).toBe(1);
    expect(cellValue(engine, sheetId, 4, 1)).toBe(4);
    expect(cellValue(engine, sheetId, 4, 2)).toBe(3);
    expect(cellValue(engine, sheetId, 4, 3)).toBe(6);
    expect(engine.getCellData(sheetId, 4, 0)?.spill).toEqual({
      kind: "anchor",
      width: 4,
      height: 1,
    });
    expect(engine.getCellData(sheetId, 4, 3)?.spill).toEqual({
      kind: "child",
      anchor: { row: 4, col: 0 },
    });
  });

  it("spills WRAPROWS results from the formula anchor and pads the last row", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 0, 3, "4");
    engine.setCellInput(sheetId, 0, 4, "5");

    engine.setCellInput(sheetId, 4, 0, '=WRAPROWS(A1:E1,3,"x")');

    expect(cellValue(engine, sheetId, 4, 0)).toBe(1);
    expect(cellValue(engine, sheetId, 4, 1)).toBe(2);
    expect(cellValue(engine, sheetId, 4, 2)).toBe(3);
    expect(cellValue(engine, sheetId, 5, 0)).toBe(4);
    expect(cellValue(engine, sheetId, 5, 1)).toBe(5);
    expect(cellValue(engine, sheetId, 5, 2)).toBe("x");
    expect(engine.getCellData(sheetId, 4, 0)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
    expect(engine.getCellData(sheetId, 5, 2)?.spill).toEqual({
      kind: "child",
      anchor: { row: 4, col: 0 },
    });
  });

  it("spills WRAPCOLS results from the formula anchor and pads the last column", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 0, 3, "4");
    engine.setCellInput(sheetId, 0, 4, "5");

    engine.setCellInput(sheetId, 7, 0, "=WRAPCOLS(A1:E1,2)");

    expect(cellValue(engine, sheetId, 7, 0)).toBe(1);
    expect(cellValue(engine, sheetId, 8, 0)).toBe(2);
    expect(cellValue(engine, sheetId, 7, 1)).toBe(3);
    expect(cellValue(engine, sheetId, 8, 1)).toBe(4);
    expect(cellValue(engine, sheetId, 7, 2)).toBe(5);
    expect(cellValue(engine, sheetId, 8, 2)).toBeInstanceOf(SpreadsheetError);
    expect((cellValue(engine, sheetId, 8, 2) as SpreadsheetError).type).toBe(ErrorType.NA);
    expect(engine.getCellData(sheetId, 7, 0)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
    expect(engine.getCellData(sheetId, 8, 2)?.spill).toEqual({
      kind: "child",
      anchor: { row: 7, col: 0 },
    });
  });

  it("spills MAKEARRAY results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 4, "=MAKEARRAY(2,3,LAMBDA(r,c,r*c))");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 0, 5)).toBe(2);
    expect(cellValue(engine, sheetId, 0, 6)).toBe(3);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 5)).toBe(4);
    expect(cellValue(engine, sheetId, 1, 6)).toBe(6);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
    expect(engine.getCellData(sheetId, 1, 6)?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 4 },
    });
  });

  it("spills BYROW results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");

    engine.setCellInput(sheetId, 4, 4, "=BYROW(A1:C2,LAMBDA(row,MAX(row)))");

    expect(cellValue(engine, sheetId, 4, 4)).toBe(3);
    expect(cellValue(engine, sheetId, 5, 4)).toBe(6);
    expect(engine.getCellData(sheetId, 4, 4)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 2,
    });
    expect(engine.getCellData(sheetId, 5, 4)?.spill).toEqual({
      kind: "child",
      anchor: { row: 4, col: 4 },
    });
  });

  it("spills BYCOL results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");

    engine.setCellInput(sheetId, 7, 4, "=BYCOL(A1:C2,LAMBDA(col,SUMSQ(col)))");

    expect(cellValue(engine, sheetId, 7, 4)).toBe(17);
    expect(cellValue(engine, sheetId, 7, 5)).toBe(29);
    expect(cellValue(engine, sheetId, 7, 6)).toBe(45);
    expect(engine.getCellData(sheetId, 7, 4)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 1,
    });
    expect(engine.getCellData(sheetId, 7, 6)?.spill).toEqual({
      kind: "child",
      anchor: { row: 7, col: 4 },
    });
  });

  it("spills MAP results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");
    engine.setCellInput(sheetId, 0, 3, "10");
    engine.setCellInput(sheetId, 0, 4, "20");
    engine.setCellInput(sheetId, 0, 5, "30");
    engine.setCellInput(sheetId, 1, 3, "40");
    engine.setCellInput(sheetId, 1, 4, "50");
    engine.setCellInput(sheetId, 1, 5, "60");

    engine.setCellInput(sheetId, 4, 4, "=MAP(A1:C2,D1:F2,LAMBDA(a,b,a+b))");

    expect(cellValue(engine, sheetId, 4, 4)).toBe(11);
    expect(cellValue(engine, sheetId, 4, 5)).toBe(22);
    expect(cellValue(engine, sheetId, 4, 6)).toBe(33);
    expect(cellValue(engine, sheetId, 5, 4)).toBe(44);
    expect(cellValue(engine, sheetId, 5, 5)).toBe(55);
    expect(cellValue(engine, sheetId, 5, 6)).toBe(66);
    expect(engine.getCellData(sheetId, 4, 4)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
    expect(engine.getCellData(sheetId, 5, 6)?.spill).toEqual({
      kind: "child",
      anchor: { row: 4, col: 4 },
    });
  });

  it("evaluates REDUCE results with omitted and explicit initial values", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");

    engine.setCellInput(sheetId, 4, 4, "=REDUCE(,A1:C2,LAMBDA(a,b,a+b^2))");
    engine.setCellInput(sheetId, 5, 4, "=REDUCE(10,A1:C2,LAMBDA(a,b,a+b))");

    expect(cellValue(engine, sheetId, 4, 4)).toBe(91);
    expect(cellValue(engine, sheetId, 5, 4)).toBe(31);
  });

  it("spills SCAN results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");

    engine.setCellInput(sheetId, 7, 4, "=SCAN(1,A1:C2,LAMBDA(a,b,a*b))");

    expect(cellValue(engine, sheetId, 7, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 7, 5)).toBe(2);
    expect(cellValue(engine, sheetId, 7, 6)).toBe(6);
    expect(cellValue(engine, sheetId, 8, 4)).toBe(24);
    expect(cellValue(engine, sheetId, 8, 5)).toBe(120);
    expect(cellValue(engine, sheetId, 8, 6)).toBe(720);
    expect(engine.getCellData(sheetId, 7, 4)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
    expect(engine.getCellData(sheetId, 8, 6)?.spill).toEqual({
      kind: "child",
      anchor: { row: 7, col: 4 },
    });
  });

  it("recalculates lambda-array helpers after source edits", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");

    engine.setCellInput(sheetId, 4, 4, "=BYROW(A1:C2,LAMBDA(row,MAX(row)))");
    engine.setCellInput(sheetId, 7, 4, "=BYCOL(A1:C2,LAMBDA(col,SUM(col)))");
    engine.setCellInput(sheetId, 10, 4, "=MAP(A1:C2,LAMBDA(a,a*2))");
    engine.setCellInput(sheetId, 13, 4, "=REDUCE(10,A1:C2,LAMBDA(a,b,a+b))");
    engine.setCellInput(sheetId, 15, 4, "=SCAN(0,A1:C2,LAMBDA(a,b,a+b))");

    expect(cellValue(engine, sheetId, 4, 4)).toBe(3);
    expect(cellValue(engine, sheetId, 5, 4)).toBe(6);
    expect(cellValue(engine, sheetId, 7, 4)).toBe(5);
    expect(cellValue(engine, sheetId, 7, 5)).toBe(7);
    expect(cellValue(engine, sheetId, 7, 6)).toBe(9);
    expect(cellValue(engine, sheetId, 10, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 11, 5)).toBe(10);
    expect(cellValue(engine, sheetId, 13, 4)).toBe(31);
    expect(cellValue(engine, sheetId, 15, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 16, 5)).toBe(15);
    expect(cellValue(engine, sheetId, 16, 6)).toBe(21);

    engine.setCellInput(sheetId, 1, 1, "50");

    expect(cellValue(engine, sheetId, 4, 4)).toBe(3);
    expect(cellValue(engine, sheetId, 5, 4)).toBe(50);
    expect(cellValue(engine, sheetId, 7, 4)).toBe(5);
    expect(cellValue(engine, sheetId, 7, 5)).toBe(52);
    expect(cellValue(engine, sheetId, 7, 6)).toBe(9);
    expect(cellValue(engine, sheetId, 10, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 11, 5)).toBe(100);
    expect(cellValue(engine, sheetId, 13, 4)).toBe(76);
    expect(cellValue(engine, sheetId, 15, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 16, 5)).toBe(60);
    expect(cellValue(engine, sheetId, 16, 6)).toBe(66);
    expect(engine.getCellData(sheetId, 10, 4)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
    expect(engine.getCellData(sheetId, 16, 6)?.spill).toEqual({
      kind: "child",
      anchor: { row: 15, col: 4 },
    });
  });

  it("keeps nested lambda bindings isolated across MAP evaluations", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");

    engine.setCellInput(
      sheetId,
      4,
      4,
      "=MAP(A1:C2,LAMBDA(a,a+SUM(MAP({1,2},LAMBDA(a,a)))))",
    );

    expect(cellValue(engine, sheetId, 4, 4)).toBe(4);
    expect(cellValue(engine, sheetId, 4, 5)).toBe(5);
    expect(cellValue(engine, sheetId, 4, 6)).toBe(6);
    expect(cellValue(engine, sheetId, 5, 4)).toBe(7);
    expect(cellValue(engine, sheetId, 5, 5)).toBe(8);
    expect(cellValue(engine, sheetId, 5, 6)).toBe(9);
    expect(engine.getCellData(sheetId, 4, 4)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
  });

  it("spills TAKE results when the row-count argument is omitted", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");
    engine.setCellInput(sheetId, 2, 0, "7");
    engine.setCellInput(sheetId, 2, 1, "8");
    engine.setCellInput(sheetId, 2, 2, "9");

    engine.setCellInput(sheetId, 0, 4, "=TAKE(A1:C3,,2)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 0, 5)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(4);
    expect(cellValue(engine, sheetId, 1, 5)).toBe(5);
    expect(cellValue(engine, sheetId, 2, 4)).toBe(7);
    expect(cellValue(engine, sheetId, 2, 5)).toBe(8);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
  });

  it("spills DROP results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");
    engine.setCellInput(sheetId, 2, 0, "7");
    engine.setCellInput(sheetId, 2, 1, "8");
    engine.setCellInput(sheetId, 2, 2, "9");

    engine.setCellInput(sheetId, 0, 4, "=DROP(A1:C3,1,1)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(5);
    expect(cellValue(engine, sheetId, 0, 5)).toBe(6);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(8);
    expect(cellValue(engine, sheetId, 1, 5)).toBe(9);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 2,
    });
  });

  it("spills DROP results when the row-count argument is omitted", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");
    engine.setCellInput(sheetId, 2, 0, "7");
    engine.setCellInput(sheetId, 2, 1, "8");
    engine.setCellInput(sheetId, 2, 2, "9");

    engine.setCellInput(sheetId, 0, 4, "=DROP(A1:C3,,1)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 0, 5)).toBe(3);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(5);
    expect(cellValue(engine, sheetId, 1, 5)).toBe(6);
    expect(cellValue(engine, sheetId, 2, 4)).toBe(8);
    expect(cellValue(engine, sheetId, 2, 5)).toBe(9);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
  });

  it("spills CHOOSECOLS results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");
    engine.setCellInput(sheetId, 2, 0, "7");
    engine.setCellInput(sheetId, 2, 1, "8");
    engine.setCellInput(sheetId, 2, 2, "9");

    engine.setCellInput(sheetId, 0, 4, "=CHOOSECOLS(A1:C3,3,1)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(3);
    expect(cellValue(engine, sheetId, 0, 5)).toBe(1);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(6);
    expect(cellValue(engine, sheetId, 1, 5)).toBe(4);
    expect(cellValue(engine, sheetId, 2, 4)).toBe(9);
    expect(cellValue(engine, sheetId, 2, 5)).toBe(7);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
  });

  it("spills CHOOSEROWS results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "3");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "5");
    engine.setCellInput(sheetId, 1, 2, "6");
    engine.setCellInput(sheetId, 2, 0, "7");
    engine.setCellInput(sheetId, 2, 1, "8");
    engine.setCellInput(sheetId, 2, 2, "9");

    engine.setCellInput(sheetId, 0, 4, "=CHOOSEROWS(A1:C3,3,1)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(7);
    expect(cellValue(engine, sheetId, 0, 5)).toBe(8);
    expect(cellValue(engine, sheetId, 0, 6)).toBe(9);
    expect(cellValue(engine, sheetId, 1, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 1, 5)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 6)).toBe(3);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
  });

  it("spills SORT results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "2");
    engine.setCellInput(sheetId, 0, 1, "b");
    engine.setCellInput(sheetId, 1, 0, "1");
    engine.setCellInput(sheetId, 1, 1, "c");
    engine.setCellInput(sheetId, 2, 0, "2");
    engine.setCellInput(sheetId, 2, 1, "a");

    engine.setCellInput(sheetId, 0, 4, "=SORT(A1:B3)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 0, 5)).toBe("c");
    expect(cellValue(engine, sheetId, 1, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 5)).toBe("b");
    expect(cellValue(engine, sheetId, 2, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 2, 5)).toBe("a");
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
  });

  it("spills SORTBY results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "2");
    engine.setCellInput(sheetId, 0, 1, "z");
    engine.setCellInput(sheetId, 1, 0, "1");
    engine.setCellInput(sheetId, 1, 1, "a");
    engine.setCellInput(sheetId, 2, 0, "2");
    engine.setCellInput(sheetId, 2, 1, "a");
    engine.setCellInput(sheetId, 3, 0, "1");
    engine.setCellInput(sheetId, 3, 1, "b");

    engine.setCellInput(sheetId, 0, 4, "=SORTBY(A1:B4,B1:B4,1,A1:A4,-1)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 0, 5)).toBe("a");
    expect(cellValue(engine, sheetId, 1, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 1, 5)).toBe("a");
    expect(cellValue(engine, sheetId, 2, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 2, 5)).toBe("b");
    expect(cellValue(engine, sheetId, 3, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 3, 5)).toBe("z");
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 4,
    });
  });

  it("preserves mixed-type SORTBY ordering across numbers, text, booleans, and errors", () => {
    engine.setCellInput(sheetId, 0, 0, "num");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 1, 0, "text-b");
    engine.setCellInput(sheetId, 1, 1, "b");
    engine.setCellInput(sheetId, 2, 0, "text-a");
    engine.setCellInput(sheetId, 2, 1, "A");
    engine.setCellInput(sheetId, 3, 0, "bool-false");
    engine.setCellInput(sheetId, 3, 1, "FALSE");
    engine.setCellInput(sheetId, 4, 0, "bool-true");
    engine.setCellInput(sheetId, 4, 1, "TRUE");
    engine.setCellInput(sheetId, 5, 0, "div0");
    engine.setCellInput(sheetId, 5, 1, "=1/0");
    engine.setCellInput(sheetId, 6, 0, "na");
    engine.setCellInput(sheetId, 6, 1, "=NA()");

    engine.setCellInput(sheetId, 0, 4, "=SORTBY(A1:B7,B1:B7,1)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe("num");
    expect(cellValue(engine, sheetId, 1, 4)).toBe("text-a");
    expect(cellValue(engine, sheetId, 2, 4)).toBe("text-b");
    expect(cellValue(engine, sheetId, 3, 4)).toBe("bool-false");
    expect(cellValue(engine, sheetId, 4, 4)).toBe("bool-true");
    expect(cellValue(engine, sheetId, 5, 4)).toBe("div0");
    expect(cellValue(engine, sheetId, 6, 4)).toBe("na");

    const div0Value = engine.getCellData(sheetId, 5, 5)?.value;
    expect(div0Value).toBeInstanceOf(SpreadsheetError);
    expect((div0Value as SpreadsheetError).type).toBe(ErrorType.DIV0);

    const naValue = engine.getCellData(sheetId, 6, 5)?.value;
    expect(naValue).toBeInstanceOf(SpreadsheetError);
    expect((naValue as SpreadsheetError).type).toBe(ErrorType.NA);
  });

  it("spills UNIQUE results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "red");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 1, 1, "blue");
    engine.setCellInput(sheetId, 2, 0, "1");
    engine.setCellInput(sheetId, 2, 1, "red");
    engine.setCellInput(sheetId, 3, 0, "3");
    engine.setCellInput(sheetId, 3, 1, "blue");

    engine.setCellInput(sheetId, 0, 4, "=UNIQUE(A1:B4)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe(1);
    expect(cellValue(engine, sheetId, 0, 5)).toBe("red");
    expect(cellValue(engine, sheetId, 1, 4)).toBe(2);
    expect(cellValue(engine, sheetId, 1, 5)).toBe("blue");
    expect(cellValue(engine, sheetId, 2, 4)).toBe(3);
    expect(cellValue(engine, sheetId, 2, 5)).toBe("blue");
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
  });

  it("spills UNIQUE exactly-once results with case-insensitive text dedupe", () => {
    engine.setCellInput(sheetId, 0, 0, "red");
    engine.setCellInput(sheetId, 1, 0, "RED");
    engine.setCellInput(sheetId, 2, 0, "blue");
    engine.setCellInput(sheetId, 3, 0, "TRUE");
    engine.setCellInput(sheetId, 4, 0, "FALSE");
    engine.setCellInput(sheetId, 5, 0, "TRUE");

    engine.setCellInput(sheetId, 0, 4, "=UNIQUE(A1:A6,,TRUE)");

    expect(cellValue(engine, sheetId, 0, 4)).toBe("blue");
    expect(cellValue(engine, sheetId, 1, 4)).toBe(false);
    expect(engine.getCellData(sheetId, 2, 4)).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 2,
    });
  });

  it("spills FILTER results from the formula anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "x");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 1, 0, "y");
    engine.setCellInput(sheetId, 1, 1, "20");
    engine.setCellInput(sheetId, 2, 0, "x");
    engine.setCellInput(sheetId, 2, 1, "30");
    engine.setCellInput(sheetId, 3, 0, "x");
    engine.setCellInput(sheetId, 3, 1, "40");

    engine.setCellInput(sheetId, 0, 4, '=FILTER(A1:B4,A1:A4="x")');

    expect(cellValue(engine, sheetId, 0, 4)).toBe("x");
    expect(cellValue(engine, sheetId, 0, 5)).toBe(10);
    expect(cellValue(engine, sheetId, 1, 4)).toBe("x");
    expect(cellValue(engine, sheetId, 1, 5)).toBe(30);
    expect(cellValue(engine, sheetId, 2, 4)).toBe("x");
    expect(cellValue(engine, sheetId, 2, 5)).toBe(40);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
  });

  it("spills FILTER results for lifted SEARCH predicates and recalculates fallback states", () => {
    engine.setCellInput(sheetId, 0, 0, "apple pie");
    engine.setCellInput(sheetId, 0, 1, "101");
    engine.setCellInput(sheetId, 0, 2, "apple");
    engine.setCellInput(sheetId, 1, 0, "berry tart");
    engine.setCellInput(sheetId, 1, 1, "202");
    engine.setCellInput(sheetId, 1, 2, "berry");
    engine.setCellInput(sheetId, 2, 0, "apricot jam");
    engine.setCellInput(sheetId, 2, 1, "303");
    engine.setCellInput(sheetId, 2, 2, "apricot");
    engine.setCellInput(sheetId, 3, 0, "melon bowl");
    engine.setCellInput(sheetId, 3, 1, "404");
    engine.setCellInput(sheetId, 3, 2, "melon");
    engine.setCellInput(sheetId, 0, 4, "ap");

    engine.setCellInput(
      sheetId,
      0,
      6,
      '=FILTER(B1:C4,ISNUMBER(SEARCH(E1,A1:A4)),"No Match")',
    );

    expect(cellValue(engine, sheetId, 0, 6)).toBe(101);
    expect(cellValue(engine, sheetId, 0, 7)).toBe("apple");
    expect(cellValue(engine, sheetId, 1, 6)).toBe(303);
    expect(cellValue(engine, sheetId, 1, 7)).toBe("apricot");
    expect(engine.getCellData(sheetId, 0, 6)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 2,
    });
    expect(engine.getCellData(sheetId, 1, 7)?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 6 },
    });

    engine.setCellInput(sheetId, 0, 4, "berry");

    expect(cellValue(engine, sheetId, 0, 6)).toBe(202);
    expect(cellValue(engine, sheetId, 0, 7)).toBe("berry");
    expect(engine.getCellData(sheetId, 1, 6)).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 7)).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 6)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 1,
    });

    engine.setCellInput(sheetId, 0, 4, "zzz");

    expect(cellValue(engine, sheetId, 0, 6)).toBe("No Match");
    expect(engine.getCellData(sheetId, 0, 7)).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 6)).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 7)).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 6)?.spill).toBeUndefined();
  });

  it("spills FILTER results for lifted arithmetic criteria masks", () => {
    engine.setCellInput(sheetId, 0, 0, "x");
    engine.setCellInput(sheetId, 1, 0, "y");
    engine.setCellInput(sheetId, 2, 0, "x");
    engine.setCellInput(sheetId, 3, 0, "x");
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 1, 1, "20");
    engine.setCellInput(sheetId, 2, 1, "30");
    engine.setCellInput(sheetId, 3, 1, "40");
    engine.setCellInput(sheetId, 0, 4, '=FILTER(A1:B4,(A1:A4="x")*(B1:B4>10),"No Match")');

    expect(cellValue(engine, sheetId, 0, 4)).toBe("x");
    expect(cellValue(engine, sheetId, 0, 5)).toBe(30);
    expect(cellValue(engine, sheetId, 1, 4)).toBe("x");
    expect(cellValue(engine, sheetId, 1, 5)).toBe(40);
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 2,
    });

    engine.setCellInput(sheetId, 3, 1, "5");

    expect(cellValue(engine, sheetId, 0, 4)).toBe("x");
    expect(cellValue(engine, sheetId, 0, 5)).toBe(30);
    expect(engine.getCellData(sheetId, 1, 4)).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 5)).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 1,
    });
  });

  it("spills column-axis FILTER, SORT, SORTBY, and UNIQUE results and recalculates projection edits", () => {
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "20");
    engine.setCellInput(sheetId, 0, 2, "30");
    engine.setCellInput(sheetId, 0, 3, "40");
    engine.setCellInput(sheetId, 1, 0, "a");
    engine.setCellInput(sheetId, 1, 1, "b");
    engine.setCellInput(sheetId, 1, 2, "c");
    engine.setCellInput(sheetId, 1, 3, "d");
    engine.setCellInput(sheetId, 2, 0, "TRUE");
    engine.setCellInput(sheetId, 2, 1, "FALSE");
    engine.setCellInput(sheetId, 2, 2, "TRUE");
    engine.setCellInput(sheetId, 2, 3, "FALSE");

    engine.setCellInput(sheetId, 4, 0, "3");
    engine.setCellInput(sheetId, 4, 1, "1");
    engine.setCellInput(sheetId, 4, 2, "2");
    engine.setCellInput(sheetId, 4, 3, "4");
    engine.setCellInput(sheetId, 5, 0, "c");
    engine.setCellInput(sheetId, 5, 1, "a");
    engine.setCellInput(sheetId, 5, 2, "b");
    engine.setCellInput(sheetId, 5, 3, "d");

    engine.setCellInput(sheetId, 7, 0, "9");
    engine.setCellInput(sheetId, 7, 1, "7");
    engine.setCellInput(sheetId, 7, 2, "8");
    engine.setCellInput(sheetId, 7, 3, "6");
    engine.setCellInput(sheetId, 8, 0, "w");
    engine.setCellInput(sheetId, 8, 1, "x");
    engine.setCellInput(sheetId, 8, 2, "y");
    engine.setCellInput(sheetId, 8, 3, "z");
    engine.setCellInput(sheetId, 10, 0, "2");
    engine.setCellInput(sheetId, 10, 1, "4");
    engine.setCellInput(sheetId, 10, 2, "1");
    engine.setCellInput(sheetId, 10, 3, "3");

    engine.setCellInput(sheetId, 12, 0, "x");
    engine.setCellInput(sheetId, 12, 1, "x");
    engine.setCellInput(sheetId, 12, 2, "y");
    engine.setCellInput(sheetId, 12, 3, "z");
    engine.setCellInput(sheetId, 13, 0, "1");
    engine.setCellInput(sheetId, 13, 1, "1");
    engine.setCellInput(sheetId, 13, 2, "2");
    engine.setCellInput(sheetId, 13, 3, "3");

    engine.setCellInput(sheetId, 0, 6, "=FILTER(A1:D2,A3:D3)");
    engine.setCellInput(sheetId, 4, 6, "=SORT(A5:D6,2,1,TRUE)");
    engine.setCellInput(sheetId, 7, 6, "=SORTBY(A8:D9,A11:D11,-1)");
    engine.setCellInput(sheetId, 12, 6, "=UNIQUE(A13:D14,TRUE)");

    expect(cellValue(engine, sheetId, 0, 6)).toBe(10);
    expect(cellValue(engine, sheetId, 0, 7)).toBe(30);
    expect(cellValue(engine, sheetId, 1, 6)).toBe("a");
    expect(cellValue(engine, sheetId, 1, 7)).toBe("c");
    expect(engine.getCellData(sheetId, 0, 6)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 2,
    });

    expect(cellValue(engine, sheetId, 4, 6)).toBe(1);
    expect(cellValue(engine, sheetId, 4, 9)).toBe(4);
    expect(cellValue(engine, sheetId, 5, 6)).toBe("a");
    expect(cellValue(engine, sheetId, 5, 9)).toBe("d");
    expect(engine.getCellData(sheetId, 4, 6)?.spill).toEqual({
      kind: "anchor",
      width: 4,
      height: 2,
    });

    expect(cellValue(engine, sheetId, 7, 6)).toBe(7);
    expect(cellValue(engine, sheetId, 7, 9)).toBe(8);
    expect(cellValue(engine, sheetId, 8, 6)).toBe("x");
    expect(cellValue(engine, sheetId, 8, 9)).toBe("y");
    expect(engine.getCellData(sheetId, 7, 6)?.spill).toEqual({
      kind: "anchor",
      width: 4,
      height: 2,
    });

    expect(cellValue(engine, sheetId, 12, 6)).toBe("x");
    expect(cellValue(engine, sheetId, 12, 8)).toBe("z");
    expect(cellValue(engine, sheetId, 13, 6)).toBe(1);
    expect(cellValue(engine, sheetId, 13, 8)).toBe(3);
    expect(engine.getCellData(sheetId, 12, 6)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });

    engine.setCellInput(sheetId, 2, 1, "TRUE");
    engine.setCellInput(sheetId, 10, 1, "0");
    engine.setCellInput(sheetId, 12, 3, "y");
    engine.setCellInput(sheetId, 13, 3, "2");

    expect(cellValue(engine, sheetId, 0, 6)).toBe(10);
    expect(cellValue(engine, sheetId, 0, 7)).toBe(20);
    expect(cellValue(engine, sheetId, 0, 8)).toBe(30);
    expect(cellValue(engine, sheetId, 1, 6)).toBe("a");
    expect(cellValue(engine, sheetId, 1, 7)).toBe("b");
    expect(cellValue(engine, sheetId, 1, 8)).toBe("c");
    expect(engine.getCellData(sheetId, 0, 6)?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });

    expect(cellValue(engine, sheetId, 7, 6)).toBe(6);
    expect(cellValue(engine, sheetId, 7, 7)).toBe(9);
    expect(cellValue(engine, sheetId, 7, 8)).toBe(8);
    expect(cellValue(engine, sheetId, 7, 9)).toBe(7);
    expect(cellValue(engine, sheetId, 8, 6)).toBe("z");
    expect(cellValue(engine, sheetId, 8, 7)).toBe("w");
    expect(cellValue(engine, sheetId, 8, 8)).toBe("y");
    expect(cellValue(engine, sheetId, 8, 9)).toBe("x");

    expect(cellValue(engine, sheetId, 12, 6)).toBe("x");
    expect(cellValue(engine, sheetId, 12, 7)).toBe("y");
    expect(cellValue(engine, sheetId, 13, 6)).toBe(1);
    expect(cellValue(engine, sheetId, 13, 7)).toBe(2);
    expect(engine.getCellData(sheetId, 12, 8)).toBeUndefined();
    expect(engine.getCellData(sheetId, 13, 8)).toBeUndefined();
    expect(engine.getCellData(sheetId, 12, 6)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 2,
    });
  });

  it("spills LINEST coefficients, blocks on a populated footprint, and re-spills after recalc", () => {
    // Training data for y = 2x at x = 1..4.
    engine.setCellInput(sheetId, 0, 0, "2");
    engine.setCellInput(sheetId, 1, 0, "4");
    engine.setCellInput(sheetId, 2, 0, "6");
    engine.setCellInput(sheetId, 3, 0, "8");
    engine.setCellInput(sheetId, 0, 1, "1");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 3, 1, "4");

    // Block the spill footprint at (0,4) (LINEST spills 1x2 so (0,4) is the blocked child).
    engine.setCellInput(sheetId, 0, 4, "blocker");
    engine.setCellInput(sheetId, 0, 3, "=LINEST(A1:A4,B1:B4)");

    const blocked = engine.getCellData(sheetId, 0, 3)?.value;
    expect(blocked).toBeInstanceOf(SpreadsheetError);
    expect((blocked as SpreadsheetError).type).toBe(ErrorType.SPILL);
    expect(cellValue(engine, sheetId, 0, 4)).toBe("blocker");

    // Clear the blocker — spill should now succeed with slope=2, intercept=0.
    engine.clearCells(sheetId, [{ row: 0, col: 4 }]);

    expect(cellValue(engine, sheetId, 0, 3)).toBe(2);
    expect(cellValue(engine, sheetId, 0, 4)).toBe(0);
    expect(engine.getCellData(sheetId, 0, 3)?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 1,
    });
    expect(engine.getCellData(sheetId, 0, 4)?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 3 },
    });

    // Edit the underlying y-values to y = 3x + 1; spilled coefficients should recalc.
    engine.setCellInput(sheetId, 0, 0, "4");
    engine.setCellInput(sheetId, 1, 0, "7");
    engine.setCellInput(sheetId, 2, 0, "10");
    engine.setCellInput(sheetId, 3, 0, "13");

    expect(cellValue(engine, sheetId, 0, 3)).toBe(3);
    expect(cellValue(engine, sheetId, 0, 4)).toBe(1);
  });

  it("detects circular references", () => {
    engine.setCellInput(sheetId, 0, 0, "=B1");
    engine.setCellInput(sheetId, 0, 1, "=A1");

    expect(cellValue(engine, sheetId, 0, 0)).toBeInstanceOf(SpreadsheetError);
  });

  it("recovers when a parse-error formula is corrected", () => {
    engine.setCellInput(sheetId, 0, 0, "=SUM(");

    let value = engine.getCellData(sheetId, 0, 0)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.NAME);

    engine.setCellInput(sheetId, 0, 0, "=SUM(1,2)");

    value = engine.getCellData(sheetId, 0, 0)?.value;
    expect(unwrapCellValue(value ?? null)).toBe(3);
  });
});

describe("SpreadsheetEngine cross-sheet references", () => {
  let engine: SpreadsheetEngine;
  let sheet1Id: string;

  beforeEach(() => {
    engine = createEngine();
    sheet1Id = firstSheetId(engine);
  });

  it("evaluates cross-sheet formulas", () => {
    engine.setCellInput(sheet1Id, 0, 0, "100");

    const sheet2Id = engine.addSheet();
    expect(sheet2Id).not.toBe(sheet1Id);

    engine.setCellInput(sheet2Id, 0, 0, "=Sheet1!A1");
    expect(unwrapCellValue(engine.getCellData(sheet2Id, 0, 0)?.value ?? null)).toBe(100);
  });

  it("re-evaluates unresolved sheet refs when a matching sheet is later added", () => {
    engine.setCellInput(sheet1Id, 0, 0, "=Sheet2!A1");

    let value = engine.getCellData(sheet1Id, 0, 0)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.REF);

    const sheet2Id = engine.addSheet();
    engine.setCellInput(sheet2Id, 0, 0, "42");

    value = engine.getCellData(sheet1Id, 0, 0)?.value;
    expect(unwrapCellValue(value ?? null)).toBe(42);
  });

  it("preserves refs when a referenced sheet is renamed", () => {
    engine.setCellInput(sheet1Id, 0, 0, "100");

    const sheet2Id = engine.addSheet();
    engine.setCellInput(sheet2Id, 0, 0, "=Sheet1!A1");

    engine.renameSheet(sheet1Id, "Input Data");

    const cell = engine.getCellData(sheet2Id, 0, 0);
    expect(cell?.input).toBe("='Input Data'!A1");
    expect(unwrapCellValue(cell?.value ?? null)).toBe(100);
  });

  it("reorders sheets without changing their identity, formulas, or native order", () => {
    engine.setCellInput(sheet1Id, 0, 0, "100");
    const sheet2Id = engine.addSheet();
    const sheet3Id = engine.addSheet();
    engine.setCellInput(sheet3Id, 0, 0, "=Sheet1!A1");

    expect(engine.moveSheet(sheet3Id, 0)).toBe(true);
    expect(engine.getState().sheetOrder).toEqual([sheet3Id, sheet1Id, sheet2Id]);
    expect(engine.getCellData(sheet3Id, 0, 0)?.input).toBe("=Sheet1!A1");
    expect(cellValue(engine, sheet3Id, 0, 0)).toBe(100);

    expect(engine.moveSheet(sheet3Id, 0)).toBe(false);
    expect(engine.moveSheet(sheet3Id, -1)).toBe(false);
    expect(engine.moveSheet(sheet3Id, 3)).toBe(false);
    expect(engine.moveSheet("missing-sheet", 1)).toBe(false);

    const restored = roundTripWorkbookDocument(engine.createWorkbookDocument());
    expect(restored.sheetOrder).toEqual([sheet3Id, sheet1Id, sheet2Id]);
  });

  it("persists hidden sheets without removing them from workbook semantics", () => {
    engine.setCellInput(sheet1Id, 0, 0, "100");
    const sheet2Id = engine.addSheet();
    engine.setCellInput(sheet2Id, 0, 0, "=Sheet1!A1");

    expect(engine.getSheetVisibility(sheet1Id)).toBe("visible");
    expect(engine.setSheetVisibility(sheet1Id, "hidden")).toBe(true);
    expect(engine.getSheetVisibility(sheet1Id)).toBe("hidden");
    expect(engine.getState().sheetOrder).toEqual([sheet1Id, sheet2Id]);
    expect(cellValue(engine, sheet2Id, 0, 0)).toBe(100);
    expect(engine.setSheetVisibility(sheet2Id, "hidden")).toBe(false);
    expect(engine.removeSheet(sheet2Id)).toBe(false);

    const restored = roundTripWorkbookDocument(engine.createWorkbookDocument());
    expect(restored.sheets[sheet1Id]?.visibility).toBe("hidden");
    expect(restored.sheets[sheet2Id]?.visibility).toBe("visible");

    expect(engine.setSheetVisibility(sheet1Id, "visible")).toBe(true);
    expect(engine.setSheetVisibility(sheet1Id, "visible")).toBe(false);
    expect(engine.setSheetVisibility("missing-sheet", "hidden")).toBe(false);
  });

  it("normalizes, persists, copies, and clears worksheet tab colors", () => {
    expect(engine.getSheetTabColor(sheet1Id)).toBeUndefined();
    expect(engine.setSheetTabColor(sheet1Id, " #AbC ")).toBe(true);
    expect(engine.getSheetTabColor(sheet1Id)).toBe("#aabbcc");
    expect(engine.getSheet(sheet1Id)?.tabColor).toBe("#aabbcc");
    expect(engine.setSheetTabColor(sheet1Id, "#AABBCC")).toBe(false);

    const beforeInvalidColor = engine.createDocumentSnapshot();
    expect(engine.setSheetTabColor(sheet1Id, "blue")).toBe(false);
    expect(engine.setSheetTabColor("missing-sheet", "#123456")).toBe(false);
    expect(engine.createDocumentSnapshot()).toEqual(beforeInvalidColor);

    const copiedSheetId = engine.duplicateSheet(sheet1Id);
    expect(copiedSheetId).not.toBeNull();
    expect(engine.getSheetTabColor(copiedSheetId!)).toBe("#aabbcc");

    const restored = roundTripWorkbookDocument(engine.createWorkbookDocument());
    expect(restored.sheets[sheet1Id]?.tabColor).toBe("#aabbcc");
    expect(restored.sheets[copiedSheetId!]?.tabColor).toBe("#aabbcc");

    expect(engine.setSheetTabColor(sheet1Id)).toBe(true);
    expect(engine.getSheetTabColor(sheet1Id)).toBeUndefined();
    expect(engine.setSheetTabColor(sheet1Id)).toBe(false);
    expect(engine.getSheetTabColor("missing-sheet")).toBeNull();
  });

  it("duplicates a sheet with fresh durable ids and copy-following references", () => {
    expect(engine.renameSheet(sheet1Id, "Data")).toBe(true);
    engine.setCellInput(sheet1Id, 0, 0, "Category");
    engine.setCellInput(sheet1Id, 0, 1, "Amount");
    engine.setCellInput(sheet1Id, 1, 0, "North");
    engine.setCellInput(sheet1Id, 1, 1, "12");
    const sourceTable = engine.createTableFromRange(sheet1Id, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "Sales" });
    expect(sourceTable).not.toBeNull();
    expect(engine.defineNamedRange("LocalAmount", {
      sheetId: sheet1Id,
      start: { row: 1, col: 1 },
      scope: { kind: "worksheet", sheetId: sheet1Id },
    })).toBe(true);

    engine.setCellInput(sheet1Id, 0, 2, "='Data'!B2+SUM(Sales[Amount])");
    engine.setCellInput(sheet1Id, 1, 2, "=LocalAmount");
    engine.formatCells(sheet1Id, [{ row: 0, col: 2 }], {
      bold: true,
      bgColor: "#d9ead3",
    });
    const validationId = engine.addListDataValidationRule(sheet1Id, {
      ranges: [{ start: { row: 0, col: 3 }, end: { row: 0, col: 3 } }],
      source: {
        kind: "range",
        sheetId: sheet1Id,
        range: { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
      },
      invalidBehavior: "reject",
      allowBlank: true,
    });
    const conditionalFormatId = engine.addConditionalFormatRule(sheet1Id, {
      ranges: [{ start: { row: 0, col: 3 }, end: { row: 0, col: 3 } }],
      condition: { type: "formula", formula: "='Data'!B2>0" },
      format: { textColor: "#137333" },
    });
    expect(engine.setWorksheetPrintSettings(sheet1Id, {
      orientation: "landscape",
      printArea: [{ start: { row: 0, col: 0 }, end: { row: 4, col: 3 } }],
    })).toBe(true);
    const sourceChart = engine.createChartSheetObject(sheet1Id, {
      anchor: { cell: { row: 4, col: 0 } },
      name: "Sales Chart",
      chart: {
        source: {
          kind: "table",
          tableId: sourceTable!.id,
          orientation: "columns",
        },
        categorySource: {
          sheetId: sheet1Id,
          range: { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
        },
      },
    });

    const copiedSheetId = engine.duplicateSheet(sheet1Id, 0);
    expect(copiedSheetId).not.toBeNull();
    expect(engine.getState().sheetOrder).toEqual([copiedSheetId, sheet1Id]);
    expect(engine.getSheet(copiedSheetId!)?.name).toBe("Data (2)");
    expect(engine.getCellData(copiedSheetId!, 0, 2)).toMatchObject({
      input: "='Data (2)'!B2+SUM(Sales_2[Amount])",
      format: { bold: true, bgColor: "#d9ead3" },
    });
    expect(cellValue(engine, copiedSheetId!, 0, 2)).toBe(24);
    expect(engine.getCellData(copiedSheetId!, 1, 2)?.input).toBe("=LocalAmount");
    expect(cellValue(engine, copiedSheetId!, 1, 2)).toBe(12);
    expect(engine.getNamedRange("LocalAmount", copiedSheetId!)).toMatchObject({
      name: "LocalAmount",
      sheetId: copiedSheetId,
      scope: { kind: "worksheet", sheetId: copiedSheetId },
      start: { row: 1, col: 1 },
      end: { row: 1, col: 1 },
    });

    const copiedTable = Object.values(engine.getTables()).find(
      (table) => table.sheetId === copiedSheetId,
    );
    expect(copiedTable).toMatchObject({ name: "Sales_2", sheetId: copiedSheetId });
    expect(copiedTable?.id).not.toBe(sourceTable?.id);

    const copiedSheet = engine.getSheet(copiedSheetId!)!;
    expect(copiedSheet.dataValidationRules?.[0]).toMatchObject({
      condition: {
        kind: "list",
        source: { kind: "range", sheetId: copiedSheetId },
      },
    });
    expect(copiedSheet.dataValidationRules?.[0]?.id).not.toBe(validationId);
    expect(copiedSheet.conditionalFormats?.[0]).toMatchObject({
      condition: { type: "formula", formula: "='Data (2)'!B2>0" },
    });
    expect(copiedSheet.conditionalFormats?.[0]?.id).not.toBe(conditionalFormatId);
    expect(engine.getWorksheetPrintSettings(copiedSheetId!)).toMatchObject({
      orientation: "landscape",
      printArea: [{ start: { row: 0, col: 0 }, end: { row: 4, col: 3 } }],
    });

    const copiedChart = Object.values(engine.getSheetObjects()).find(
      (object) => object.sheetId === copiedSheetId && object.kind === "chart",
    );
    expect(copiedChart?.id).not.toBe(sourceChart?.id);
    expect(copiedChart).toMatchObject({
      name: "Sales Chart (2)",
      chart: {
        source: { kind: "table", tableId: copiedTable?.id },
        categorySource: { sheetId: copiedSheetId },
      },
    });

    const secondCopyId = engine.duplicateSheet(sheet1Id);
    expect(engine.getSheet(secondCopyId!)?.name).toBe("Data (3)");
    const beforeInvalidCopy = engine.createDocumentSnapshot();
    expect(engine.duplicateSheet("missing-sheet")).toBeNull();
    expect(engine.duplicateSheet(sheet1Id, -1)).toBeNull();
    expect(engine.createDocumentSnapshot()).toEqual(beforeInvalidCopy);

    const restored = roundTripWorkbookDocument(engine.createWorkbookDocument());
    expect(restored.sheetOrder).toEqual(engine.getState().sheetOrder);
    expect(restored.sheets[copiedSheetId!]?.name).toBe("Data (2)");
    expect(restored.tables?.[copiedTable!.id]?.sheetId).toBe(copiedSheetId);
  });

  it("copies local names that target another worksheet without retargeting them", () => {
    const targetSheetId = engine.addSheet();
    engine.setCellInput(targetSheetId, 0, 0, "42");
    expect(engine.defineNamedRange("ExternalTarget", {
      sheetId: targetSheetId,
      start: { row: 0, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet1Id },
    })).toBe(true);

    const copiedSheetId = engine.duplicateSheet(sheet1Id);
    expect(copiedSheetId).not.toBeNull();
    expect(engine.getNamedRange("ExternalTarget", copiedSheetId!)).toMatchObject({
      sheetId: targetSheetId,
      scope: { kind: "worksheet", sheetId: copiedSheetId },
    });
  });

  it("maps copied Pivot-backed local names to the copied PivotTable", () => {
    const dataSheetId = engine.addSheet();
    [
      ["Region", "Sales"],
      ["East", "10"],
      ["West", "20"],
    ].forEach((values, row) => values.forEach((value, col) => {
      engine.setCellInput(dataSheetId, row, col, value);
    }));
    const sourceId = "duplicate-name-pivot-source";
    expect(engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId: dataSheetId,
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
    }))).toMatchObject({ id: sourceId });
    const created = engine.createPivotTable({
      anchor: { row: 5, col: 0 },
      definition: {
        columnFieldIds: [],
        filters: [],
        measures: [{
          caption: "Sum of Sales",
          id: "sales-sum",
          sourceFieldId: `${sourceId}:field:2`,
          summarizeBy: "sum",
        }],
        rowFieldIds: [`${sourceId}:field:1`],
      },
      sheetId: sheet1Id,
      sourceId,
    });
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    expect(engine.defineNamedRange("PivotReport", {
      sheetId: sheet1Id,
      start: created.pivotTable.anchor,
      scope: { kind: "worksheet", sheetId: sheet1Id },
      source: {
        kind: "pivotTableResult",
        pivotTableId: created.pivotTable.id,
      },
    })).toBe(true);

    const copiedSheetId = engine.duplicateSheet(sheet1Id);
    expect(copiedSheetId).not.toBeNull();
    const copiedPivot = Object.values(engine.getPivotTables()).find(
      (pivotTable) => pivotTable.sheetId === copiedSheetId,
    );
    expect(copiedPivot).toBeDefined();
    expect(engine.getNamedRange("PivotReport", copiedSheetId!)).toMatchObject({
      source: {
        kind: "pivotTableResult",
        pivotTableId: copiedPivot?.id,
      },
      scope: { kind: "worksheet", sheetId: copiedSheetId },
    });
  });

  it("rejects duplicate sheet names so refs stay unambiguous", () => {
    engine.setCellInput(sheet1Id, 0, 0, "5");
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet1Id },
    })).toBe(true);

    const sheet2Id = engine.addSheet();
    engine.setCellInput(sheet2Id, 0, 0, "7");
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet2Id,
      start: { row: 0, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet2Id },
    })).toBe(true);
    engine.setCellInput(sheet1Id, 0, 1, "=Sheet2!Rate");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(7);

    expect(engine.renameSheet(sheet2Id, "sheet1")).toBe(false);

    expect(engine.getState().sheets[sheet2Id].name).toBe("Sheet2");
    expect(engine.getState().sheets[sheet1Id].name).toBe("Sheet1");
    expect(engine.getCellData(sheet1Id, 0, 1)?.input).toBe("=Sheet2!Rate");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(7);
  });

  it("allocates a unique default sheet name after deletion", () => {
    const sheet2Id = engine.addSheet();
    const sheet3Id = engine.addSheet();
    engine.setCellInput(sheet3Id, 0, 0, "4");
    engine.setCellInput(sheet1Id, 0, 0, "=Sheet3!A1");

    expect(engine.removeSheet(sheet2Id)).toBe(true);
    const addedSheetId = engine.addSheet();
    expect(engine.getSheet(addedSheetId)?.name).toBe("Sheet4");
    engine.setCellInput(addedSheetId, 0, 0, "30");

    expect(cellValue(engine, sheet1Id, 0, 0)).toBe(4);
    expect(engine.moveSheet(addedSheetId, 1)).toBe(true);
    expect(engine.getState().sheetOrder).toEqual([
      sheet1Id,
      addedSheetId,
      sheet3Id,
    ]);
    expect(cellValue(engine, sheet1Id, 0, 0)).toBe(4);
  });

  it("recalculates refs when a referenced sheet is removed", () => {
    engine.setCellInput(sheet1Id, 0, 0, "123");

    const sheet2Id = engine.addSheet();
    engine.setCellInput(sheet2Id, 0, 0, "=Sheet1!A1");

    engine.removeSheet(sheet1Id);

    const value = engine.getCellData(sheet2Id, 0, 0)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.REF);
  });
});

describe("SpreadsheetEngine named ranges", () => {
  let engine: SpreadsheetEngine;
  let sheet1Id: string;

  beforeEach(() => {
    engine = createEngine();
    sheet1Id = firstSheetId(engine);
  });

  it("evaluates workbook-scoped named ranges and tracks their dependencies", () => {
    engine.setCellInput(sheet1Id, 0, 0, "5");
    engine.setCellInput(sheet1Id, 1, 0, "7");

    expect(engine.defineNamedRange("Sales", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
      end: { row: 1, col: 0 },
    })).toBe(true);

    engine.setCellInput(sheet1Id, 0, 1, "=SUM(Sales)");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(12);

    engine.setCellInput(sheet1Id, 1, 0, "9");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(14);
  });

  it("resolves worksheet- and workbook-qualified names without local shadowing", () => {
    engine.setWorkbookName("WorkbookFile");
    const sheet2Id = engine.addSheet();
    engine.renameSheet(sheet2Id, "Inputs");
    engine.setCellInput(sheet1Id, 0, 0, "5");
    engine.setCellInput(sheet1Id, 1, 0, "7");
    engine.setCellInput(sheet2Id, 0, 0, "11");
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    })).toBe(true);
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 1, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet1Id },
    })).toBe(true);
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet2Id,
      start: { row: 0, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet2Id },
    })).toBe(true);

    engine.setCellInput(sheet2Id, 0, 1, "=Rate");
    engine.setCellInput(sheet2Id, 1, 1, "=Sheet1!Rate");
    engine.setCellInput(sheet2Id, 2, 1, "=WorkbookFile!Rate");
    engine.setCellInput(sheet2Id, 3, 1, "=Typo!Rate");
    engine.setCellInput(sheet2Id, 4, 1, "=OtherWorkbook!Rate");
    expect(cellValue(engine, sheet2Id, 0, 1)).toBe(11);
    expect(cellValue(engine, sheet2Id, 1, 1)).toBe(7);
    expect(cellValue(engine, sheet2Id, 2, 1)).toBe(5);
    for (const row of [3, 4]) {
      const invalidQualifierValue = engine.getCellData(sheet2Id, row, 1)?.value;
      expect(invalidQualifierValue).toBeInstanceOf(SpreadsheetError);
      expect((invalidQualifierValue as SpreadsheetError).type).toBe(ErrorType.NAME);
    }

    engine.setCellInput(sheet1Id, 1, 0, "13");
    engine.setCellInput(sheet1Id, 0, 0, "17");
    expect(cellValue(engine, sheet2Id, 1, 1)).toBe(13);
    expect(cellValue(engine, sheet2Id, 2, 1)).toBe(17);
  });

  it("rewrites current-workbook-qualified names when the workbook is renamed", () => {
    engine.setWorkbookName("Book1");
    engine.setCellInput(sheet1Id, 0, 0, "5");
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    })).toBe(true);
    expect(engine.defineNamedFormula("DoubleRate", {
      refersTo: "=Book1!Rate*2",
      baseSheetId: sheet1Id,
    })).toBe(true);

    engine.setCellInput(sheet1Id, 0, 1, "=Book1!Rate");
    engine.setCellInput(sheet1Id, 1, 1, "=Book1!Missing");
    engine.setCellInput(sheet1Id, 2, 1, "=Book1!A1");
    engine.setCellInput(sheet1Id, 3, 1, "=DoubleRate");
    expect(engine.addCustomFormulaDataValidationRule(sheet1Id, {
      ranges: [{ start: { row: 0, col: 2 }, end: { row: 0, col: 2 } }],
      formula: "=Book1!Rate>0",
    })).toBeTruthy();
    expect(engine.addNumericDataValidationRule(sheet1Id, {
      ranges: [{ start: { row: 0, col: 3 }, end: { row: 0, col: 3 } }],
      mode: "decimal",
      operator: "greaterThan",
      operand: { kind: "formula", formula: "=Book1!Rate" },
    })).toBeTruthy();
    expect(engine.addConditionalFormatRule(sheet1Id, {
      ranges: [{ start: { row: 3, col: 0 }, end: { row: 3, col: 0 } }],
      condition: { type: "formula", formula: "=Book1!Rate>0" },
      format: { bgColor: "#dcfce7" },
    })).toBeTruthy();

    engine.setCellInput(sheet1Id, 0, 4, "Input");
    engine.setCellInput(sheet1Id, 0, 5, "Derived");
    engine.setCellInput(sheet1Id, 1, 4, "One");
    const table = engine.createTableFromRange(sheet1Id, {
      topLeft: { row: 0, col: 4 },
      bottomRight: { row: 1, col: 5 },
    }, { name: "RatesTable" });
    expect(table).not.toBeNull();
    engine.setCellInput(sheet1Id, 1, 5, "=Book1!Rate");
    const document = engine.createWorkbookDocument();
    document.tables![table!.id]!.columns[1]!.total = {
      function: "sum",
      customFormula: "=Book1!Rate",
    };
    engine = SpreadsheetEngine.fromDocument(document, {
      persistence: null,
      workbookName: "Book1",
    });

    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(5);
    expect(cellValue(engine, sheet1Id, 3, 1)).toBe(10);

    engine.setWorkbookName("Book2");

    expect(engine.getCellData(sheet1Id, 0, 1)?.input).toBe("=Book2!Rate");
    expect(engine.getCellData(sheet1Id, 1, 1)?.input).toBe("=Book1!Missing");
    expect(engine.getCellData(sheet1Id, 2, 1)?.input).toBe("=Book1!A1");
    expect(engine.getNamedRange("DoubleRate")?.refersTo).toBe("=Book2!Rate*2");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(5);
    expect(cellValue(engine, sheet1Id, 3, 1)).toBe(10);

    const rules = engine.getSheet(sheet1Id)?.dataValidationRules ?? [];
    expect(rules.find((rule) => rule.condition.kind === "customFormula")?.condition)
      .toMatchObject({ formula: "=Book2!Rate>0" });
    expect(rules.find((rule) => rule.condition.kind === "number")?.condition)
      .toMatchObject({ operand: { kind: "formula", formula: "=Book2!Rate" } });
    expect(engine.getSheet(sheet1Id)?.conditionalFormats?.[0]?.condition).toEqual({
      type: "formula",
      formula: "=Book2!Rate>0",
    });
    expect(engine.getTable(table!.id)?.columns[1]).toMatchObject({
      calculatedFormula: "=Book2!Rate",
      total: { customFormula: "=Book2!Rate" },
    });
  });

  it("rejects a workbook rename that would collide with a worksheet qualifier", () => {
    engine.setWorkbookName("Book1");
    engine.setCellInput(sheet1Id, 0, 0, "5");
    engine.setCellInput(sheet1Id, 1, 0, "7");
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    })).toBe(true);
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 1, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet1Id },
    })).toBe(true);
    engine.setCellInput(sheet1Id, 0, 1, "=Book1!Rate");

    expect(engine.setWorkbookName(" sheet1 ")).toBe(false);

    expect(engine.getWorkbookName()).toBe("Book1");
    expect(engine.getCellData(sheet1Id, 0, 1)?.input).toBe("=Book1!Rate");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(5);
  });

  it("reserves a configured workbook qualifier during initial sheet creation", () => {
    const configuredEngine = createEngine({ workbookName: "sheet1" });
    const initialSheetId = firstSheetId(configuredEngine);

    expect(configuredEngine.getWorkbookName()).toBe("sheet1");
    expect(configuredEngine.getSheet(initialSheetId)?.name).toBe("Sheet2");

    configuredEngine.setCellInput(initialSheetId, 0, 0, "5");
    expect(configuredEngine.defineNamedRange("Rate", {
      sheetId: initialSheetId,
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    })).toBe(true);
    configuredEngine.setCellInput(initialSheetId, 0, 1, "=sheet1!Rate");
    expect(cellValue(configuredEngine, initialSheetId, 0, 1)).toBe(5);
  });

  it("rejects a configured workbook qualifier that collides with a persisted sheet", () => {
    const persistedState = engine.createPersistedState();
    const restoredEngine = new SpreadsheetEngine({
      persistence: {
        load: () => persistedState,
        save: () => {},
      },
      workbookName: "sheet1",
      rows: 20,
      cols: 10,
    });

    expect(restoredEngine.getWorkbookName()).toBeUndefined();
    expect(restoredEngine.getSheet(firstSheetId(restoredEngine))?.name).toBe("Sheet1");
  });

  it("rejects a sheet rename that would collide with the workbook qualifier", () => {
    engine.setWorkbookName("Book1");
    engine.setCellInput(sheet1Id, 0, 0, "5");
    engine.setCellInput(sheet1Id, 1, 0, "7");
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    })).toBe(true);
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 1, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet1Id },
    })).toBe(true);
    engine.setCellInput(sheet1Id, 0, 1, "=Book1!Rate");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(5);

    expect(engine.renameSheet(sheet1Id, "book1")).toBe(false);

    expect(engine.getSheet(sheet1Id)?.name).toBe("Sheet1");
    expect(engine.getCellData(sheet1Id, 0, 1)?.input).toBe("=Book1!Rate");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(5);
  });

  it("reserves the workbook qualifier when allocating a default sheet name", () => {
    engine.setWorkbookName("Sheet2");
    engine.setCellInput(sheet1Id, 0, 0, "5");
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    })).toBe(true);
    engine.setCellInput(sheet1Id, 0, 1, "=Sheet2!Rate");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(5);

    const addedSheetId = engine.addSheet();

    expect(engine.getSheet(addedSheetId)?.name).toBe("Sheet3");
    expect(engine.getCellData(sheet1Id, 0, 1)?.input).toBe("=Sheet2!Rate");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(5);
  });

  it("reserves the workbook qualifier when allocating a copied sheet name", () => {
    expect(engine.renameSheet(sheet1Id, "Data")).toBe(true);
    engine.setWorkbookName("Data (2)");
    engine.setCellInput(sheet1Id, 0, 0, "5");
    engine.setCellInput(sheet1Id, 1, 0, "7");
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    })).toBe(true);
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 1, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet1Id },
    })).toBe(true);
    engine.setCellInput(sheet1Id, 0, 1, "='Data (2)'!Rate");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(5);

    const copiedSheetId = engine.duplicateSheet(sheet1Id);

    expect(copiedSheetId).not.toBeNull();
    expect(engine.getSheet(copiedSheetId!)?.name).toBe("Data (3)");
    expect(engine.getCellData(sheet1Id, 0, 1)?.input).toBe("='Data (2)'!Rate");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(5);
  });

  it("evaluates constants, formulas, relative references, and reusable formulas", () => {
    engine.setCellInput(sheet1Id, 0, 0, "3");
    engine.setCellInput(sheet1Id, 1, 0, "7");
    engine.setCellInput(sheet1Id, 0, 1, "4");
    engine.setCellInput(sheet1Id, 1, 1, "9");
    engine.setCellInput(sheet1Id, 0, 4, "13");
    engine.setCellInput(sheet1Id, 1, 4, "17");
    expect(engine.defineNamedFormula("TaxRate", {
      refersTo: "=0.2",
      baseSheetId: sheet1Id,
    })).toBe(true);
    expect(engine.defineNamedFormula("Total", {
      refersTo: "=SUM($A$1:$A$2)",
      baseSheetId: sheet1Id,
    })).toBe(true);
    expect(engine.defineNamedFormula("PreviousColumn", {
      refersTo: "=A1",
      baseSheetId: sheet1Id,
      baseCell: { row: 0, col: 1 },
    })).toBe(true);
    expect(engine.defineNamedFormula("Double", {
      refersTo: "=LAMBDA(value,value*2)",
      baseSheetId: sheet1Id,
    })).toBe(true);
    expect(engine.defineNamedFormula("MixedReference", {
      refersTo: "=$A1+A$1",
      baseSheetId: sheet1Id,
      baseCell: { row: 1, col: 1 },
    })).toBe(true);
    expect(engine.defineNamedFormula("Disjoint", {
      refersTo: "=$A$1:$A$2,$E$1:$E$2",
      baseSheetId: sheet1Id,
    })).toBe(true);

    engine.setCellInput(sheet1Id, 0, 3, "=100*TaxRate");
    engine.setCellInput(sheet1Id, 1, 3, "=Total");
    engine.setCellInput(sheet1Id, 1, 2, "=PreviousColumn");
    engine.setCellInput(sheet1Id, 2, 3, "=Double(6)");
    engine.setCellInput(sheet1Id, 3, 3, "=SUM(Disjoint)");
    engine.setCellInput(sheet1Id, 4, 3, "=AREAS(Disjoint)");
    engine.setCellInput(sheet1Id, 2, 2, "=MixedReference");
    expect(cellValue(engine, sheet1Id, 0, 3)).toBe(20);
    expect(cellValue(engine, sheet1Id, 1, 3)).toBe(10);
    expect(cellValue(engine, sheet1Id, 1, 2)).toBe(9);
    expect(cellValue(engine, sheet1Id, 2, 3)).toBe(12);
    expect(cellValue(engine, sheet1Id, 3, 3)).toBe(40);
    expect(cellValue(engine, sheet1Id, 4, 3)).toBe(2);
    expect(cellValue(engine, sheet1Id, 2, 2)).toBe(11);

    engine.setCellInput(sheet1Id, 1, 0, "11");
    expect(cellValue(engine, sheet1Id, 1, 3)).toBe(14);
    expect(cellValue(engine, sheet1Id, 3, 3)).toBe(44);
    expect(cellValue(engine, sheet1Id, 2, 2)).toBe(15);
  });

  it("re-evaluates formulas when a named range is defined later", () => {
    engine.setCellInput(sheet1Id, 0, 0, "11");
    engine.setCellInput(sheet1Id, 0, 1, "=Revenue*2");

    let value = engine.getCellData(sheet1Id, 0, 1)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.NAME);

    expect(engine.defineNamedRange("Revenue", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
    })).toBe(true);
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(22);
  });

  it("recalculates formulas when a named range is retargeted or removed", () => {
    engine.setCellInput(sheet1Id, 0, 0, "3");
    engine.setCellInput(sheet1Id, 1, 0, "8");
    engine.defineNamedRange("Revenue", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
    });
    engine.setCellInput(sheet1Id, 0, 1, "=Revenue");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(3);

    expect(engine.defineNamedRange("Revenue", {
      sheetId: sheet1Id,
      start: { row: 1, col: 0 },
    })).toBe(true);
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(8);

    expect(engine.removeNamedRange("Revenue")).toBe(true);
    const value = engine.getCellData(sheet1Id, 0, 1)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.NAME);
  });

  it("keeps workbook-scoped named ranges working across sheet renames", () => {
    const inputSheetId = engine.addSheet();
    engine.renameSheet(inputSheetId, "Input");
    engine.setCellInput(inputSheetId, 0, 0, "42");
    engine.defineNamedRange("Budget", {
      sheetId: inputSheetId,
      start: { row: 0, col: 0 },
    });

    engine.setCellInput(sheet1Id, 0, 0, "=Budget");
    expect(cellValue(engine, sheet1Id, 0, 0)).toBe(42);

    engine.renameSheet(inputSheetId, "Forecast");
    expect(engine.getCellData(sheet1Id, 0, 0)?.input).toBe("=Budget");
    expect(cellValue(engine, sheet1Id, 0, 0)).toBe(42);
  });

  it("retains workbook names as #REF! when their target sheet is deleted", () => {
    const sourceSheetId = engine.addSheet();
    engine.setCellInput(sourceSheetId, 0, 0, "25");
    engine.defineNamedRange("Budget", {
      sheetId: sourceSheetId,
      start: { row: 0, col: 0 },
    });
    engine.setCellInput(sheet1Id, 0, 0, "=Budget");
    expect(cellValue(engine, sheet1Id, 0, 0)).toBe(25);

    expect(engine.removeSheet(sourceSheetId)).toBe(true);
    const value = engine.getCellData(sheet1Id, 0, 0)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.REF);
    expect(engine.getNamedRange("Budget")).toMatchObject({
      sheetId: sourceSheetId,
      referenceError: ErrorType.REF,
    });
  });

  it("keeps deleted-sheet references in formula-defined names permanently broken", () => {
    const sourceSheetId = engine.addSheet();
    expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
    engine.setCellInput(sourceSheetId, 0, 0, "25");
    expect(engine.defineNamedFormula("FormulaTarget", {
      refersTo: "=Inputs!A1",
      baseSheetId: sheet1Id,
    })).toBe(true);
    engine.setCellInput(sheet1Id, 0, 0, "=FormulaTarget");
    expect(cellValue(engine, sheet1Id, 0, 0)).toBe(25);

    expect(engine.removeSheet(sourceSheetId)).toBe(true);
    expect(engine.getNamedRange("FormulaTarget")?.refersTo).toBe("=#REF!");
    let value = engine.getCellData(sheet1Id, 0, 0)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.REF);

    const replacementSheetId = engine.addSheet();
    expect(engine.renameSheet(replacementSheetId, "Inputs")).toBe(true);
    engine.setCellInput(replacementSheetId, 0, 0, "99");
    value = engine.getCellData(sheet1Id, 0, 0)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.REF);
  });

  it("retains a name as #REF! when its entire target range is deleted", () => {
    engine.setCellInput(sheet1Id, 2, 0, "25");
    expect(engine.defineNamedRange("Budget", {
      sheetId: sheet1Id,
      start: { row: 2, col: 0 },
    })).toBe(true);
    engine.setCellInput(sheet1Id, 0, 1, "=Budget");

    expect(engine.deleteRows(sheet1Id, 2, 1)).toBe(true);
    expect(engine.getNamedRange("Budget")).toMatchObject({
      referenceError: ErrorType.REF,
    });
    const value = engine.getCellData(sheet1Id, 0, 1)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.REF);
  });

  it("persists workbook-scoped named ranges with the document", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => persistedState,
      save: (state: PersistedState) => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };

    const persistedEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const persistedSheetId = firstSheetId(persistedEngine);
    persistedEngine.setCellInput(persistedSheetId, 0, 0, "15");
    persistedEngine.defineNamedRange("Revenue", {
      sheetId: persistedSheetId,
      start: { row: 0, col: 0 },
    });
    persistedEngine.setCellInput(persistedSheetId, 0, 1, "=Revenue*2");

    const savedState = persistence.load();
    expect(savedState).not.toBeNull();
    if (!savedState) {
      throw new Error("Expected persisted state to be saved");
    }

    expect(savedState.namedRanges).toMatchObject({
      REVENUE: {
        name: "Revenue",
        sheetId: persistedSheetId,
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      },
    });

    const restoredEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const restoredSheetId = firstSheetId(restoredEngine);
    expect(restoredEngine.getNamedRange("Revenue")).toMatchObject({
      name: "Revenue",
      sheetId: restoredSheetId,
    });
    expect(cellValue(restoredEngine, restoredSheetId, 0, 1)).toBe(30);
  });

  it("persists general definitions and broken names for later repair", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => persistedState,
      save: (state: PersistedState) => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };
    const persistedEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const formulaSheetId = firstSheetId(persistedEngine);
    expect(persistedEngine.defineNamedFormula("TaxRate", {
      refersTo: "=0.2",
      baseSheetId: formulaSheetId,
      comment: "FY26 planning rate",
    })).toBe(true);
    persistedEngine.setCellInput(formulaSheetId, 0, 0, "=TaxRate*100");
    const removedSheetId = persistedEngine.addSheet();
    expect(persistedEngine.defineNamedRange("DeletedTarget", {
      sheetId: removedSheetId,
      start: { row: 0, col: 0 },
    })).toBe(true);
    expect(persistedEngine.removeSheet(removedSheetId)).toBe(true);

    const restoredEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    expect(restoredEngine.getNamedRange("TaxRate")).toMatchObject({
      refersTo: "=0.2",
      comment: "FY26 planning rate",
    });
    expect(cellValue(restoredEngine, formulaSheetId, 0, 0)).toBe(20);
    expect(restoredEngine.getNamedRange("DeletedTarget")).toMatchObject({
      referenceError: ErrorType.REF,
    });
  });

  it("rejects invalid workbook-scoped named range names", () => {
    expect(engine.defineNamedRange("A1", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
    })).toBe(false);
    expect(engine.defineNamedRange("TRUE", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
    })).toBe(false);
    expect(engine.getNamedRanges()).toEqual({});
  });

  it("resolves worksheet names before workbook names and isolates local renames", () => {
    const sheet2Id = engine.addSheet();
    engine.setCellInput(sheet1Id, 0, 0, "3");
    engine.setCellInput(sheet2Id, 0, 0, "9");
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    })).toBe(true);
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet2Id,
      start: { row: 0, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet2Id },
    })).toBe(true);

    engine.setCellInput(sheet1Id, 0, 1, "=Rate");
    engine.setCellInput(sheet2Id, 0, 1, "=Rate");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(3);
    expect(cellValue(engine, sheet2Id, 0, 1)).toBe(9);

    expect(engine.renameNamedRange(
      "Rate",
      "LocalRate",
      { kind: "worksheet", sheetId: sheet2Id },
    )).toBe(true);
    expect(engine.getCellData(sheet1Id, 0, 1)?.input).toBe("=Rate");
    expect(engine.getCellData(sheet2Id, 0, 1)?.input).toBe("=LocalRate");
  });

  it("renames qualified uses according to the definition they resolve to", () => {
    engine.setWorkbookName("WorkbookFile");
    const sheet2Id = engine.addSheet();
    engine.setCellInput(sheet1Id, 0, 0, "3");
    engine.setCellInput(sheet1Id, 1, 0, "7");
    engine.setCellInput(sheet2Id, 0, 0, "9");
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    })).toBe(true);
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 1, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet1Id },
    })).toBe(true);
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet2Id,
      start: { row: 0, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet2Id },
    })).toBe(true);
    engine.setCellInput(sheet2Id, 1, 0, "=Sheet1!Rate");
    engine.setCellInput(sheet2Id, 2, 0, "=WorkbookFile!Rate");

    expect(engine.renameNamedRange("Rate", "GlobalRate")).toBe(true);
    expect(engine.getCellData(sheet2Id, 1, 0)?.input).toBe("=Sheet1!Rate");
    expect(engine.getCellData(sheet2Id, 2, 0)?.input).toBe("=WorkbookFile!GlobalRate");
    expect(cellValue(engine, sheet2Id, 2, 0)).toBe(3);

    expect(engine.renameNamedRange(
      "Rate",
      "LocalRate",
      { kind: "worksheet", sheetId: sheet1Id },
    )).toBe(true);
    expect(engine.getCellData(sheet2Id, 1, 0)?.input).toBe("=Sheet1!LocalRate");
    expect(cellValue(engine, sheet2Id, 1, 0)).toBe(7);
  });

  it("does not rename LAMBDA parameters or their bound references", () => {
    engine.setCellInput(sheet1Id, 0, 0, "2");
    expect(engine.defineNamedRange("Rate", {
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
    })).toBe(true);
    expect(engine.defineNamedFormula("Adder", {
      refersTo: "=LAMBDA(Rate,TaxRate,Rate+TaxRate)",
      baseSheetId: sheet1Id,
    })).toBe(true);
    engine.setCellInput(sheet1Id, 0, 1, "=Adder(2,3)");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(5);

    expect(engine.renameNamedRange("Rate", "TaxRate")).toBe(true);
    expect(engine.getNamedRange("Adder")?.refersTo)
      .toBe("=LAMBDA(Rate,TaxRate,Rate+TaxRate)");
    expect(cellValue(engine, sheet1Id, 0, 1)).toBe(5);
  });

  it("persists worksheet scope and restores its formula resolution", () => {
    let persistedState: PersistedState | null = null;
    const persistence = {
      load: (): PersistedState | null => persistedState,
      save: (state: PersistedState) => {
        persistedState = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };
    const persistedEngine = new SpreadsheetEngine({ persistence, rows: 20, cols: 10 });
    const localSheetId = firstSheetId(persistedEngine);
    persistedEngine.setCellInput(localSheetId, 0, 0, "12");
    persistedEngine.defineNamedRange("LocalInput", {
      sheetId: localSheetId,
      start: { row: 0, col: 0 },
      scope: { kind: "worksheet", sheetId: localSheetId },
    });
    persistedEngine.setCellInput(localSheetId, 0, 1, "=LocalInput*2");

    const restored = new SpreadsheetEngine({ persistence, rows: 20, cols: 10 });
    const restoredSheetId = firstSheetId(restored);
    expect(restored.getNamedRange("LocalInput", restoredSheetId)?.scope).toEqual({
      kind: "worksheet",
      sheetId: restoredSheetId,
    });
    expect(cellValue(restored, restoredSheetId, 0, 1)).toBe(24);
  });
});

describe("SpreadsheetEngine document commands", () => {
  let engine: SpreadsheetEngine;
  let sheetId: string;

  beforeEach(() => {
    engine = createEngine();
    sheetId = firstSheetId(engine);
  });

  it("clears a range through the document API", () => {
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "20");

    engine.clearCells(sheetId, [
      { row: 0, col: 0 },
      { row: 0, col: 1 },
    ]);

    expect(cellValue(engine, sheetId, 0, 0)).toBeNull();
    expect(cellValue(engine, sheetId, 0, 1)).toBeNull();
  });

  it("applies formatting to explicit coordinates", () => {
    engine.setCellInput(sheetId, 0, 0, "text");

    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Georgia, serif",
      fontSize: 18,
      verticalAlign: "bottom",
      wrapStyle: "clip",
    });

    expect(engine.getCellData(sheetId, 0, 0)?.format).toMatchObject({
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Georgia, serif",
      fontSize: 18,
      verticalAlign: "bottom",
      wrapStyle: "clip",
    });
  });

  it("trims and clears font family formatting", () => {
    engine.setCellInput(sheetId, 0, 0, "text");

    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      bold: true,
      fontFamily: "  Georgia, serif  ",
    });
    expect(engine.getCellData(sheetId, 0, 0)?.format).toMatchObject({
      bold: true,
      fontFamily: "Georgia, serif",
    });

    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      fontFamily: undefined,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.format).toMatchObject({
      bold: true,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.format?.fontFamily).toBeUndefined();
  });

  it("clamps and clears font size formatting", () => {
    engine.setCellInput(sheetId, 0, 0, "text");

    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      fontSize: 5.2,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.format?.fontSize).toBe(6);

    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      fontSize: 99,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.format?.fontSize).toBe(72);

    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      fontSize: undefined,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.format?.fontSize).toBeUndefined();
  });

  it("applies individual border patches in a single pass", () => {
    engine.patchBorderEdges(sheetId, [
      {
        key: createBorderEdgeKey("horizontal", 0, 0),
        style: { color: "#ff0000", width: 3, lineStyle: "solid" },
      },
      {
        key: createBorderEdgeKey("vertical", 2, 0),
        style: { color: "#111827", width: 1, lineStyle: "solid" },
      },
      {
        key: createBorderEdgeKey("horizontal", 1, 1),
        style: { color: "#111827", width: 1, lineStyle: "solid" },
      },
    ]);

    const borderEdges = engine.getState().sheets[sheetId].borderEdges;
    expect(getCellBorderStyle(borderEdges, 0, 0, "top")).toMatchObject({
      color: "#ff0000",
      width: 3,
    });
    expect(getCellBorderStyle(borderEdges, 0, 1, "right")).toMatchObject({
      color: "#111827",
      width: 1,
    });
    expect(getCellBorderStyle(borderEdges, 0, 1, "bottom")).toMatchObject({
      color: "#111827",
      width: 1,
    });
  });

  it("keeps shared seam patches separate for each owner", () => {
    const seamKey = createBorderEdgeKey("vertical", 1, 0);

    engine.patchBorderEdges(sheetId, [
      {
        key: seamKey,
        owner: "start",
        style: { color: "#111827", width: 1, lineStyle: "solid" },
      },
      {
        key: seamKey,
        owner: "end",
        style: { color: "#ff0000", width: 3, lineStyle: "dashed" },
      },
    ]);

    const borderEdges = engine.getState().sheets[sheetId].borderEdges;
    expect(getCellBorderStyle(borderEdges, 0, 0, "right")).toMatchObject({
      color: "#111827",
      width: 1,
      lineStyle: "solid",
    });
    expect(getCellBorderStyle(borderEdges, 0, 1, "left")).toMatchObject({
      color: "#ff0000",
      width: 3,
      lineStyle: "dashed",
    });
  });

  it("updates row heights and column widths", () => {
    engine.setColumnWidth(sheetId, 1, 120);
    engine.setRowHeight(sheetId, 2, 44);
    engine.setColumnWidths(sheetId, [
      { col: 1, width: null },
      { col: 2, width: 12 },
    ]);

    expect(engine.getSheet(sheetId)?.columnWidths[1]).toBeUndefined();
    expect(engine.getSheet(sheetId)?.columnWidths[2]).toBe(30);
    expect(engine.getSheet(sheetId)?.rowHeights[2]).toBe(44);
  });

  it("clamps row heights to the minimum", () => {
    engine.setRowHeight(sheetId, 2, MIN_ROW_HEIGHT - 5);

    expect(engine.getSheet(sheetId)?.rowHeights[2]).toBe(MIN_ROW_HEIGHT);
  });

  it("does not manually hide the last effectively visible row", () => {
    const filteredRows = Array.from({ length: 20 }, (_, row) => row)
      .filter((row) => row !== 3);

    expect(engine.setFilteredRows(sheetId, filteredRows)).toBe(true);

    expect(engine.hideRows(sheetId, 3)).toBe(false);
    expect(engine.getState().sheets[sheetId].hiddenRows?.[3]).toBeUndefined();
  });

  it("evaluates text, blank, and numeric range filter criteria", () => {
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Alpha");
    engine.setCellInput(sheetId, 1, 1, "12");
    engine.setCellInput(sheetId, 2, 0, "Beta");
    engine.setCellInput(sheetId, 2, 1, "8");
    engine.setCellInput(sheetId, 3, 0, "");
    engine.setCellInput(sheetId, 3, 1, "15");

    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 1 },
      },
      { 0: { type: "contains", value: "alp" } },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true, 3: true });

    expect(engine.setFilterColumnCriterion(
      sheetId,
      1,
      { type: "greaterThan", value: 10 },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filters?.criteria[1]).toEqual({
      type: "greaterThan",
      value: 10,
    });
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true, 3: true });

    expect(engine.clearFilterColumnCriterion(sheetId, 0)).toBe(true);
    expect(engine.getState().sheets[sheetId].filters?.criteria).toEqual({
      1: { type: "greaterThan", value: 10 },
    });
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });

    expect(engine.clearFilterColumnCriterion(sheetId, 1)).toBe(true);
    expect(engine.getState().sheets[sheetId].filters?.criteria).toEqual({});
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({});

    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 1 },
      },
      { 0: { type: "blank" } },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true, 2: true });

    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 1 },
      },
      {
        0: { type: "nonBlank" },
        1: { type: "greaterThan", value: 10 },
      },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true, 3: true });

    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 1 },
      },
      {
        0: { type: "oneOf", values: ["Beta"], includeBlank: true },
      },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true });

    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 1 },
      },
      {
        0: { type: "beginsWith", value: "al" },
      },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true, 3: true });

    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 1 },
      },
      {
        0: {
          type: "compound",
          operator: "or",
          criteria: [
            { type: "beginsWith", value: "al" },
            { type: "endsWith", value: "ta" },
          ],
        },
      },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 3: true });

    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 1 },
      },
      {
        0: {
          type: "compound",
          operator: "and",
          criteria: [
            { type: "contains", value: "a" },
            { type: "notEndsWith", value: "a" },
          ],
        },
      },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true, 2: true, 3: true });

    engine.formatCells(sheetId, [{ row: 1, col: 0 }, { row: 3, col: 0 }], { bgColor: "#34A853" });
    engine.formatCells(sheetId, [{ row: 2, col: 0 }], { textColor: "#EA4335" });

    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 1 },
      },
      {
        0: { type: "color", target: "bgColor", color: "#34A853" },
      },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });

    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 1 },
      },
      {
        0: { type: "color", target: "textColor", color: "#EA4335" },
      },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true, 3: true });
  });

  it("routes range filters through filter targets", () => {
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 1, 1, "12");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 2, 1, "8");
    engine.setCellInput(sheetId, 3, 0, "Open");
    engine.setCellInput(sheetId, 3, 1, "15");

    const target = { kind: "range" as const, sheetId };
    const bounds = {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 1 },
    };

    expect(engine.applyFilterTarget(target, bounds, {
      0: { type: "equals", value: "Open" },
    })).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });

    expect(engine.setFilterTargetColumnCriterion(
      target,
      1,
      { type: "greaterThan", value: 12 },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true, 2: true });

    expect(engine.clearFilterTargetColumnCriterion(target, 0)).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true, 2: true });

    expect(engine.clearFilterTarget(target)).toBe(true);
    expect(engine.getState().sheets[sheetId].filters).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({});
  });

  it("stores table filters on table metadata and applies them to row visibility", () => {
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Open");
    engine.setCellInput(sheetId, 1, 1, "12");
    engine.setCellInput(sheetId, 2, 0, "Closed");
    engine.setCellInput(sheetId, 2, 1, "8");
    engine.setCellInput(sheetId, 3, 0, "Open");
    engine.setCellInput(sheetId, 3, 1, "15");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 1 },
    });
    expect(table).not.toBeNull();
    const target = { kind: "table" as const, sheetId, tableId: table!.id };

    expect(engine.setFilterTargetColumnCriterion(
      target,
      0,
      { type: "equals", value: "Open" },
    )).toBe(true);
    expect(engine.getTable(table!.id)?.filter?.criteria[0]).toEqual({
      type: "equals",
      value: "Open",
    });
    expect(engine.getState().sheets[sheetId].filters).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true });
    expect(engine.clearRangeFilters(sheetId)).toBe(false);

    expect(engine.setFilterTargetColumnCriterion(
      target,
      1,
      { type: "greaterThan", value: 12 },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true, 2: true });

    expect(engine.clearFilterTargetColumnCriterion(target, 0)).toBe(true);
    expect(engine.getTable(table!.id)?.filter?.criteria).toEqual({
      1: { type: "greaterThan", value: 12 },
    });
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true, 2: true });

    expect(engine.clearFilterTarget(target)).toBe(true);
    expect(engine.getTable(table!.id)?.filter).toBeUndefined();
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({});
  });

  it("sorts table filter targets and stores sort state on table metadata", () => {
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Pending");
    engine.setCellInput(sheetId, 1, 1, "30");
    engine.setCellInput(sheetId, 2, 0, "Open");
    engine.setCellInput(sheetId, 2, 1, "10");
    engine.setCellInput(sheetId, 3, 0, "Closed");
    engine.setCellInput(sheetId, 3, 1, "20");

    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 1 },
    });
    expect(table).not.toBeNull();
    const target = { kind: "table" as const, sheetId, tableId: table!.id };

    expect(engine.sortFilterTargetByColumn(target, 0, "asc")).toBe(true);
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Closed");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Pending");
    expect(engine.getTable(table!.id)?.filter?.sort).toEqual({
      kind: "value",
      col: 0,
      order: "asc",
    });
    expect(engine.getState().sheets[sheetId].filters).toBeUndefined();

    engine.formatCells(sheetId, [{ row: 2, col: 0 }], { bgColor: "#34A853" });
    expect(engine.sortFilterTargetByColor(target, 0, "bgColor", "#34A853")).toBe(true);
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Open");
    expect(engine.getCellData(sheetId, 1, 0)?.format?.bgColor).toBe("#34A853");
    expect(engine.getTable(table!.id)?.filter?.sort).toEqual({
      kind: "color",
      col: 0,
      target: "bgColor",
      color: "#34a853",
    });
  });

  it("evaluates date-specific range filter criteria by calendar day", () => {
    const jan1 = buildDateSerial(2024, 1, 1);
    const jan2 = buildDateSerial(2024, 1, 2);
    const jan3 = buildDateSerial(2024, 1, 3);

    engine.setCellInput(sheetId, 0, 0, "Due");
    engine.setCellInput(sheetId, 1, 0, "2024-01-01");
    engine.setCellInput(sheetId, 2, 0, "2024-01-02");
    engine.setCellInput(sheetId, 3, 0, "2024-01-02 15:00");
    engine.setCellInput(sheetId, 4, 0, "2024-01-03");
    engine.setCellInput(sheetId, 5, 0, "pending");

    expect(cellValue(engine, sheetId, 1, 0)).toBe(jan1);
    expect(cellValue(engine, sheetId, 2, 0)).toBe(jan2);
    expect(cellValue(engine, sheetId, 4, 0)).toBe(jan3);

    const bounds = {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 5, col: 0 },
    };

    expect(engine.applyRangeFilter(
      sheetId,
      bounds,
      { 0: { type: "dateEquals", value: jan2 } },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filters?.criteria[0]).toEqual({
      type: "dateEquals",
      value: jan2,
    });
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true, 4: true, 5: true });

    expect(engine.applyRangeFilter(
      sheetId,
      bounds,
      { 0: { type: "dateBefore", value: jan2 } },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true, 3: true, 4: true, 5: true });

    expect(engine.applyRangeFilter(
      sheetId,
      bounds,
      { 0: { type: "dateAfter", value: jan2 } },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 1: true, 2: true, 3: true, 5: true });

    expect(engine.applyRangeFilter(
      sheetId,
      bounds,
      { 0: { type: "dateNotEquals", value: jan2 } },
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].filteredRows).toEqual({ 2: true, 3: true });
  });

  it("adds, removes, and renames sheets", () => {
    const secondSheetId = engine.addSheet();
    expect(engine.getState().sheetOrder).toHaveLength(2);

    expect(engine.renameSheet(secondSheetId, "Planning")).toBe(true);
    expect(engine.getState().sheets[secondSheetId].name).toBe("Planning");

    expect(engine.removeSheet(secondSheetId)).toBe(true);
    expect(engine.getState().sheetOrder).toEqual([sheetId]);
  });

  it("does not remove the last remaining sheet", () => {
    expect(engine.removeSheet(sheetId)).toBe(false);
    expect(engine.getState().sheetOrder).toHaveLength(1);
  });

  it("merges a range by keeping the top-left cell and discarding covered cells", () => {
    engine.setCellInput(sheetId, 0, 0, "keep");
    engine.setCellInput(sheetId, 0, 1, "discard");
    engine.setCellInput(sheetId, 1, 0, "discard too");

    const result = engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });

    expect(result).toEqual({ ok: true, changed: true });
    expect(engine.getSheet(sheetId)?.merges[cellKey(0, 0)]).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });
    expect(engine.getSheet(sheetId)?.cells[cellKey(0, 0)]?.input).toBe("keep");
    expect(engine.getSheet(sheetId)?.cells[cellKey(0, 1)]).toBeUndefined();
    expect(engine.getSheet(sheetId)?.cells[cellKey(1, 0)]).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 1)).toBeUndefined();
  });

  it("merges selected rows horizontally while keeping each row anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "keep top");
    engine.setCellInput(sheetId, 0, 1, "discard top");
    engine.setCellInput(sheetId, 1, 0, "keep bottom");
    engine.setCellInput(sheetId, 1, 1, "discard bottom");

    const result = engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, "horizontal");

    expect(result).toEqual({ ok: true, changed: true });
    expect(engine.getSheet(sheetId)?.merges).toEqual({
      [cellKey(0, 0)]: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 1 },
      },
      [cellKey(1, 0)]: {
        start: { row: 1, col: 0 },
        end: { row: 1, col: 1 },
      },
    });
    expect(engine.getSheet(sheetId)?.cells[cellKey(0, 0)]?.input).toBe("keep top");
    expect(engine.getSheet(sheetId)?.cells[cellKey(1, 0)]?.input).toBe("keep bottom");
    expect(engine.getSheet(sheetId)?.cells[cellKey(0, 1)]).toBeUndefined();
    expect(engine.getSheet(sheetId)?.cells[cellKey(1, 1)]).toBeUndefined();
  });

  it("merges selected columns vertically while keeping each column anchor", () => {
    engine.setCellInput(sheetId, 0, 0, "keep left");
    engine.setCellInput(sheetId, 1, 0, "discard left");
    engine.setCellInput(sheetId, 0, 1, "keep right");
    engine.setCellInput(sheetId, 1, 1, "discard right");

    const result = engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, "vertical");

    expect(result).toEqual({ ok: true, changed: true });
    expect(engine.getSheet(sheetId)?.merges).toEqual({
      [cellKey(0, 0)]: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 0 },
      },
      [cellKey(0, 1)]: {
        start: { row: 0, col: 1 },
        end: { row: 1, col: 1 },
      },
    });
    expect(engine.getSheet(sheetId)?.cells[cellKey(0, 0)]?.input).toBe("keep left");
    expect(engine.getSheet(sheetId)?.cells[cellKey(0, 1)]?.input).toBe("keep right");
    expect(engine.getSheet(sheetId)?.cells[cellKey(1, 0)]).toBeUndefined();
    expect(engine.getSheet(sheetId)?.cells[cellKey(1, 1)]).toBeUndefined();
  });

  it("rejects merges that overlap an existing merged region", () => {
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });

    const result = engine.mergeRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 2 },
    });

    expect(result).toEqual({ ok: false, reason: "overlap" });
  });

  it("allows horizontal merges to reuse exact existing row merges", () => {
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 1 },
    });

    const result = engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, "horizontal");

    expect(result).toEqual({ ok: true, changed: true });
    expect(engine.getSheet(sheetId)?.merges).toEqual({
      [cellKey(0, 0)]: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 1 },
      },
      [cellKey(1, 0)]: {
        start: { row: 1, col: 0 },
        end: { row: 1, col: 1 },
      },
    });
  });

  it("rejects horizontal merges that conflict with an existing vertical merge", () => {
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 0 },
    });

    const result = engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, "horizontal");

    expect(result).toEqual({ ok: false, reason: "overlap" });
  });

  it("rejects horizontal merges for single-column selections", () => {
    const result = engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 0 },
    }, "horizontal");

    expect(result).toEqual({ ok: false, reason: "single-cell" });
  });

  it("splits merged regions and preserves the anchor cell", () => {
    engine.setCellInput(sheetId, 0, 0, "keep");
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });

    expect(engine.splitRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 1, col: 1 },
    })).toBe(true);

    expect(engine.getSheet(sheetId)?.merges).toEqual({});
    expect(engine.getSheet(sheetId)?.cells[cellKey(0, 0)]?.input).toBe("keep");
    expect(engine.getCellData(sheetId, 1, 1)).toBeUndefined();
  });
});

describe("SpreadsheetEngine merged cell formula semantics", () => {
  let engine: SpreadsheetEngine;
  let sheetId: string;

  beforeEach(() => {
    engine = createEngine();
    sheetId = firstSheetId(engine);
  });

  it("keeps single-cell refs tied to their original covered cells after merge", () => {
    engine.setCellInput(sheetId, 0, 0, "5");
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });
    engine.setCellInput(sheetId, 0, 2, "=B1");

    expect(cellValue(engine, sheetId, 0, 2)).toBeNull();
  });

  it("treats covered cells as empty in ranges while keeping anchor cells visible", () => {
    engine.setCellInput(sheetId, 0, 0, "5");
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });
    engine.setCellInput(sheetId, 0, 2, "=SUM(A1:B2)");
    engine.setCellInput(sheetId, 1, 2, "=SUM(B1:B2)");

    expect(cellValue(engine, sheetId, 0, 2)).toBe(5);
    expect(cellValue(engine, sheetId, 1, 2)).toBe(0);
  });

  it("recalculates formulas against discarded covered cells when merging", () => {
    engine.setCellInput(sheetId, 0, 1, "7");
    engine.setCellInput(sheetId, 0, 2, "=B1");
    expect(cellValue(engine, sheetId, 0, 2)).toBe(7);

    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    });

    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("=B1");
    expect(cellValue(engine, sheetId, 0, 2)).toBeNull();
  });

  it("treats covered cells from horizontal merges as empty while keeping row anchors visible", () => {
    engine.setCellInput(sheetId, 0, 0, "5");
    engine.setCellInput(sheetId, 1, 0, "7");
    engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, "horizontal");
    engine.setCellInput(sheetId, 0, 2, "=SUM(A1:B2)");
    engine.setCellInput(sheetId, 1, 2, "=SUM(B1:B2)");

    expect(cellValue(engine, sheetId, 0, 2)).toBe(12);
    expect(cellValue(engine, sheetId, 1, 2)).toBe(0);
  });
});

describe("SpreadsheetEngine subscriptions", () => {
  it("notifies listeners on document changes", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    let count = 0;
    engine.subscribe(() => count++);

    engine.setCellInput(sheetId, 1, 1, "hello");
    expect(count).toBeGreaterThan(0);
  });

  it("unsubscribes listeners correctly", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    let count = 0;
    const unsubscribe = engine.subscribe(() => count++);

    engine.setCellInput(sheetId, 1, 1, "hello");
    const afterFirst = count;

    unsubscribe();
    engine.setCellInput(sheetId, 2, 2, "world");
    expect(count).toBe(afterFirst);
  });
});

describe("SpreadsheetEngine realistic document workflow", () => {
  it("builds a small budget sheet and keeps totals consistent", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "Rent");
    engine.setCellInput(sheetId, 0, 1, "1200");
    engine.setCellInput(sheetId, 1, 0, "Food");
    engine.setCellInput(sheetId, 1, 1, "400");
    engine.setCellInput(sheetId, 2, 0, "Transport");
    engine.setCellInput(sheetId, 2, 1, "150");
    engine.setCellInput(sheetId, 3, 0, "Total");
    engine.setCellInput(sheetId, 3, 1, "=SUM(B1:B3)");

    expect(cellValue(engine, sheetId, 3, 1)).toBe(1750);

    engine.setCellInput(sheetId, 1, 1, "500");
    expect(cellValue(engine, sheetId, 3, 1)).toBe(1850);
  });
});
