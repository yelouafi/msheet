import { beforeEach, describe, expect, it } from "vitest";
import {
  __resetDisplayCacheForTests,
  formatCellDisplay,
  formatCellValue,
  getCellDisplayColor,
} from "../cell-display";
import { numberBackend } from "@msheet/engine/numeric";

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

  it("infers date display from temporal input when no explicit format is set", () => {
    expect(formatCellValue({
      input: "2024-01-02",
      value: numberBackend.fromNumber(45293),
      source: { kind: "temporal", temporalKind: "date" },
    })).toBe("1/2/2024");
  });

  it("renders inferred temporal display using the provided locale", () => {
    expect(formatCellValue({
      input: "2/1/2024",
      value: numberBackend.fromNumber(45293),
      source: { kind: "temporal", temporalKind: "date" },
    }, "en-GB")).toBe("02/01/2024");
  });

  it("renders inferred temporal display using the explicit date-order preference", () => {
    expect(formatCellValue({
      input: "2/1/2024",
      value: numberBackend.fromNumber(45293),
      source: { kind: "temporal", temporalKind: "date" },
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
