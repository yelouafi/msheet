import { describe, expect, it } from "vitest";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { createEmptyWorkbook } from "../model/create-workbook";
import { restoreValue, storeValue } from "../model/value";
import { prepareCustomColor, prepareSettings } from "../features/settings";
import { CommandCoordinator } from "../internal/command-coordinator";
import type { WorkbookSettings, WorkbookState } from "../model/workbook";

describe("workbook aggregate", () => {
  it("owns construction settings and separates authored and calculated cells", () => {
    const settings = { locale: "fr-fr" };
    const state = createEmptyWorkbook({ rows: 40, cols: 12, settings });
    settings.locale = "en-US";
    expect(state.document.settings.locale).toBe("fr-FR");
    expect(state.document.sheets["sheet-1"].gridRows).toBe(40);
    expect(state.document.sheets["sheet-1"].cells).toBeNull();
    expect(state.calculation.cells["sheet-1"]).toBeNull();
    expect(Object.keys(state.document)).toEqual([
      "sheets", "sheetOrder", "namedRanges", "tables", "pivotSources", "pivotTables",
      "sheetObjects", "defaultGrid", "settings", "customColors", "defaultTextColor",
    ]);
  });

  it.each([0, -1, 0.5, Infinity, NaN])("rejects invalid grid dimension %s", (dimension) => {
    expect(() => createEmptyWorkbook({ rows: dimension })).toThrow();
    expect(() => createEmptyWorkbook({ cols: dimension })).toThrow();
  });

  it("rejects invalid settings without modifying the previous aggregate", () => {
    const initial = createEmptyWorkbook();
    for (const patch of [{ functionLanguage: "xx" }, { locale: "not a locale" }, { dateOrderPreference: "other" }, { currencySymbol: "USD\n" }, { displayLanguage: "fr" }]) {
      expect(() => prepareSettings(initial.document.settings, patch as Partial<WorkbookSettings>)).toThrow();
    }
    expect(initial.document.settings.locale).toBe("en-US");
    expect(prepareSettings(initial.document.settings, { locale: "en-US" })).toBe(initial.document.settings);
  });

  it("restores settings and custom colors through the same exact history boundary", async () => {
    // Exercise real workbook data; the production dispatcher will also prepare
    // dependent formula/render semantics before configuration is published.
    type Command = { kind: "settings"; patch: Partial<WorkbookSettings> } | { kind: "color"; color: string };
    const initial = createEmptyWorkbook();
    const coordinator = new CommandCoordinator<WorkbookState, Command>(initial, (base, command) => {
      const document = base.state.document;
      return { status: "prepared", state: {
        ...base.state,
        document: command.kind === "settings"
          ? { ...document, settings: prepareSettings(document.settings, command.patch) }
          : { ...document, customColors: prepareCustomColor(document.customColors, command.color) },
      } };
    }, () => {});
    const settings = await coordinator.execute({ kind: "settings", patch: { locale: "fr-FR", decimalSeparator: "," } });
    const color = await coordinator.execute({ kind: "color", color: "#aAbBcC" });
    if (settings.status !== "committed" || color.status !== "committed") throw Error("Expected committed changes");
    expect(coordinator.read().state.document.customColors).toEqual(["#aabbcc"]);
    await coordinator.restore(color.commit.history, "undo");
    await coordinator.restore(settings.commit.history, "undo");
    expect(coordinator.read().state).toBe(initial);
    expect(initial.document.settings.locale).toBe("en-US");
    expect(initial.document.customColors).toEqual([]);
  });

  it("retains existing custom-color normalization, recency and capacity semantics", () => {
    let colors: readonly string[] = [];
    for (let index = 0; index < 30; index++) colors = prepareCustomColor(colors, `#${index.toString(16).padStart(6, "0")}`);
    expect(colors).toHaveLength(18);
    expect(prepareCustomColor(colors, colors[0])).toBe(colors);
    expect(prepareCustomColor(colors, " #ABC ")[0]).toBe("#aabbcc");
    const moved = prepareCustomColor(colors, colors[4]);
    expect(moved[0]).toBe(colors[4]);
    expect(new Set(moved).size).toBe(18);
  });
});

describe("formula value ownership", () => {
  it.each(Object.values(ErrorType))("owns and reconstructs %s errors", type => {
    const original = new SpreadsheetError(type, "detail");
    const stored = storeValue(original);
    original.message = "later mutation";
    expect(stored).toEqual({ kind: "error", type, message: "detail" });
    const first = restoreValue(stored) as SpreadsheetError;
    first.message = "reader mutation";
    expect(restoreValue(stored)).toEqual(new SpreadsheetError(type, "detail"));
  });

  it("owns numeric data and rejects nonfinite or accessor-backed values", () => {
    const original = { kind: "number" as const, value: 2 };
    const stored = storeValue(original);
    original.value = 3;
    expect(restoreValue(stored)).toEqual({ kind: "number", value: 2 });
    expect(storeValue({ kind: "number", value: -0 })).toEqual({ kind: "number", value: 0 });
    expect(() => storeValue({ kind: "number", value: Infinity })).toThrow();
    expect(() => storeValue(Object.defineProperty({ kind: "number" }, "value", { get: () => { throw Error("executed"); } }) as never)).toThrow("accessors");
  });
});
