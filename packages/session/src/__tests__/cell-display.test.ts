import { numberBackend } from "@msheet/core/numeric";
import { beforeEach, describe, expect, it } from "vitest";
import {
  __resetDisplayCacheForTests,
  formatCellDisplay,
  formatCellValue,
  getCellDisplayColor,
  getCellDisplayTextAlign,
  getCellDisplayTextColor,
  isCellErrorValue,
} from "../cell-display";
import { SpreadsheetError, ErrorType } from "@msheet/core/errors";
import {
  DEFAULT_CUSTOM_FORMAT_PREVIEW_CELL,
  DISPLAY_FORMAT_PERCENT_VALUE,
  formatDisplayFormatPreview,
  getCurrencyDisplayFormatValue,
  getDisplayFormatMenuSections,
  getDisplayFormatPreview,
  getDisplayFormatUiLabel,
  getResolvedCurrencySymbol,
  getSpreadsheetSettingsPreview,
  isCustomDisplayFormatValue,
  stepDisplayFormatDecimalPlaces,
  type DisplayFormatLabelKey,
} from "../display-format-menu";

describe("formatCellValue", () => {
  beforeEach(() => {
    __resetDisplayCacheForTests();
  });

  it("hides binary float noise in general display", () => {
    expect(formatCellValue({
      input: "=0.1+0.2",
      value: numberBackend.fromNumber(0.1 + 0.2),
    })).toBe("0.3");
  });

  it("supports decimal placeholder formats", () => {
    expect(formatCellValue({
      input: "1.2",
      value: numberBackend.fromNumber(1.2),
      format: { displayFormat: "0.00" },
    })).toBe("1.20");
  });

  it("supports grouped decimal formats", () => {
    expect(formatCellValue({
      input: "1000.5",
      value: numberBackend.fromNumber(1000.5),
      format: { displayFormat: "#,##0.00" },
    })).toBe("1,000.50");
  });

  it("renders general numeric display using explicit separators", () => {
    expect(formatCellValue({
      input: "1.234,5",
      value: numberBackend.fromNumber(1234.5),
    }, undefined, "browser", ",", ".")).toBe("1234,5");
  });

  it("renders grouped numeric formats using explicit separators", () => {
    expect(formatCellValue({
      input: "1234.5",
      value: numberBackend.fromNumber(1234.5),
      format: { displayFormat: "#,##0.00" },
    }, undefined, "browser", ",", ".")).toBe("1.234,50");
  });

  it("renders temporal input as a General number when no explicit format is set", () => {
    expect(formatCellValue({
      input: "2024-01-02",
      value: numberBackend.fromNumber(45293),
      source: { kind: "temporal", temporalKind: "date" },
    })).toBe("45293");
  });

  it("renders regional date formats using the provided locale", () => {
    expect(formatCellValue({
      input: "2/1/2024",
      value: numberBackend.fromNumber(45293),
      source: { kind: "temporal", temporalKind: "date" },
      format: {displayFormat: "m/d/yy"},
    }, "en-GB")).toBe("02/01/2024");
  });

  it("renders regional date formats using the explicit date-order preference", () => {
    expect(formatCellValue({
      input: "2/1/2024",
      value: numberBackend.fromNumber(45293),
      source: { kind: "temporal", temporalKind: "date" },
      format: {displayFormat: "m/d/yy"},
    }, "en-US", "dmy")).toBe("2/1/2024");
  });

  it("renders custom text sections for string values", () => {
    expect(formatCellValue({
      input: "hello",
      value: "hello",
      format: { displayFormat: "0.00;[Red]-0.00;\"text \"@" },
    })).toBe("hello");

    expect(formatCellValue({
      input: "hello",
      value: "hello",
      format: { displayFormat: "0.00;[Red]-0.00;\"zero\";\"text \"@" },
    })).toBe("text hello");
  });

  it("exposes display-format color overrides for UI renderers", () => {
    expect(getCellDisplayColor({
      input: "-12.5",
      value: numberBackend.fromNumber(-12.5),
      format: { displayFormat: "0.00;[Blue]-0.00" },
    })).toBe("#0000ff");
  });

  it("exposes text alignment and color semantics for UI renderers", () => {
    expect(getCellDisplayTextAlign({
      input: "12",
      value: numberBackend.fromNumber(12),
    })).toBe("right");
    expect(getCellDisplayTextAlign({
      input: "12",
      value: numberBackend.fromNumber(12),
      format: { displayFormat: "@" },
    })).toBe("left");
    expect(getCellDisplayTextAlign({
      input: "12",
      value: numberBackend.fromNumber(12),
      format: { align: "center" },
    })).toBe("center");

    const errorCell = {
      input: "=1/0",
      value: new SpreadsheetError(ErrorType.DIV0),
      format: { textColor: "#0b8043" },
    };
    expect(isCellErrorValue(errorCell)).toBe(true);
    expect(getCellDisplayTextColor(errorCell, { text: "#DIV/0!" })).toBe("#cc0000");
    expect(getCellDisplayTextColor({
      input: "-12.5",
      value: numberBackend.fromNumber(-12.5),
      format: { textColor: "#0b8043" },
    }, { text: "-12.50", color: "#0000ff" })).toBe("#0000ff");
  });

  it("returns a combined memoized display payload for UI rendering", () => {
    expect(formatCellDisplay({
      input: "-12.5",
      value: numberBackend.fromNumber(-12.5),
      format: { displayFormat: "0.00;[Blue]-0.00" },
    })).toEqual({
      text: "-12.50",
      color: "#0000ff",
    });
  });

  it("keeps recently used entries cached when the memo reaches capacity", () => {
    const hotCell = {
      input: "1",
      value: numberBackend.fromNumber(1),
      format: { displayFormat: "0.00" },
    };
    const first = formatCellDisplay(hotCell);

    for (let index = 0; index < 4095; index++) {
      formatCellDisplay({
        input: String(index + 2),
        value: numberBackend.fromNumber(index + 2),
        format: { displayFormat: "0.00" },
      });
    }

    expect(formatCellDisplay(hotCell)).toBe(first);

    formatCellDisplay({
      input: "4098",
      value: numberBackend.fromNumber(4098),
      format: { displayFormat: "0.00" },
    });

    expect(formatCellDisplay(hotCell)).toBe(first);
  });
});

describe("display format menu helpers", () => {
  it("builds display-format menu models and previews for UI callers", () => {
    const label = (key: DisplayFormatLabelKey) => key;
    const currencyFormat = getCurrencyDisplayFormatValue("€");
    const sections = getDisplayFormatMenuSections({
      currencySymbol: "€",
      locale: "fr-FR",
      dateOrderPreference: "browser",
    });

    expect(sections.flat().some((option) => option.displayFormat === currencyFormat)).toBe(true);
    expect(getDisplayFormatUiLabel(DISPLAY_FORMAT_PERCENT_VALUE, "€", "fr-FR", "browser", label))
      .toBe("toolbar.displayFormat.percent");
    expect(isCustomDisplayFormatValue("\"kg\" 0.0", "€", "fr-FR", "browser")).toBe(true);
    expect(stepDisplayFormatDecimalPlaces(undefined, 1)).toBe("#,##0.000");
    expect(getDisplayFormatPreview(
      { id: "number", labelKey: "toolbar.displayFormat.number", displayFormat: "#,##0.00", previewKind: "number" },
      "fr-FR",
      "browser",
      ",",
      ".",
      "fr",
    )).toBe("1.000,12");
    expect(formatDisplayFormatPreview(
      DEFAULT_CUSTOM_FORMAT_PREVIEW_CELL,
      "#,##0.00",
      "fr-FR",
      "browser",
      ",",
      ".",
      "fr",
    ).text).toBe("1.234,56");
  });

  it("resolves settings preview values without app-level locale helpers", () => {
    const preview = getSpreadsheetSettingsPreview({
      locale: "fr-FR",
      functionLanguage: "",
      dateOrderPreference: "browser",
      decimalSeparator: "",
      thousandsSeparator: "",
    });

    expect(preview.resolvedFunctionLanguage).toBe("fr");
    expect(preview.resolvedDateOrder).toBe("DMY");
    expect(preview.resolvedSeparators.decimalSeparator).toBe(",");
    expect(getResolvedCurrencySymbol("fr-FR", "£")).toBe("£");
  });
});
