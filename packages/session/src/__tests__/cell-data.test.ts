import { describe, expect, it } from "vitest";
import { numberBackend } from "@msheet/core/numeric";
import {
  areCellDataEqual,
  cloneCellData,
  getStableCellData,
} from "../cell-data";
import type { CellData } from "@msheet/core/types";

describe("cell data stability helpers", () => {
  it("clones nested render-relevant cell data defensively", () => {
    const cell: CellData = {
      input: "12",
      value: numberBackend.fromNumber(12),
      source: { kind: "number", fractionDigits: 0, isPercent: false },
      format: {
        fontFamily: "Inter",
        dataBar: {
          color: "#0b8043",
          ratio: 0.5,
          axisRatio: 0.25,
          axisColor: "#000",
          direction: "positive",
          showValue: true,
        },
      },
      spill: { kind: "child", anchor: { row: 1, col: 2 } },
      hyperlink: {
        kind: "range",
        sheetId: "sheet-2",
        range: { start: { row: 3, col: 4 }, end: { row: 5, col: 6 } },
      },
      note: { author: "Ada", text: "Review" },
    };

    const clone = cloneCellData(cell);

    expect(clone).toEqual(cell);
    expect(clone).not.toBe(cell);
    expect(clone?.source).not.toBe(cell.source);
    expect(clone?.format).not.toBe(cell.format);
    expect(clone?.format?.dataBar).not.toBe(cell.format?.dataBar);
    expect(clone?.spill).not.toBe(cell.spill);
    expect(clone?.hyperlink).not.toBe(cell.hyperlink);
    expect(clone?.note).not.toBe(cell.note);
    if (clone?.hyperlink?.kind === "range" && cell.hyperlink?.kind === "range") {
      expect(clone.hyperlink.range).not.toBe(cell.hyperlink.range);
      expect(clone.hyperlink.range.start).not.toBe(cell.hyperlink.range.start);
    }
    expect(clone?.spill?.kind).toBe("child");
    expect(cell.spill?.kind).toBe("child");
    if (clone?.spill?.kind === "child" && cell.spill?.kind === "child") {
      expect(clone.spill.anchor).not.toBe(cell.spill.anchor);
    }
  });

  it("reuses previous cell data when the effective payload is equivalent", () => {
    const previous = cloneCellData({
      input: "12",
      value: numberBackend.fromNumber(12),
      source: { kind: "number", fractionDigits: 0, isPercent: false },
      format: { fontSize: 13, textColor: "#188038" },
      spill: { kind: "anchor", width: 2, height: 1 },
    })!;
    const next: CellData = {
      input: "12",
      value: numberBackend.fromNumber(12),
      source: { kind: "number", fractionDigits: 0, isPercent: false },
      format: { fontSize: 13, textColor: "#188038" },
      spill: { kind: "anchor", width: 2, height: 1 },
    };

    expect(areCellDataEqual(previous, next)).toBe(true);
    expect(getStableCellData(previous, next)).toBe(previous);
  });

  it("returns a fresh clone when visible cell semantics change", () => {
    const previous = cloneCellData({
      input: "12",
      value: numberBackend.fromNumber(12),
      format: { fontSize: 13 },
      spill: { kind: "anchor", width: 1, height: 1 },
    })!;

    expect(getStableCellData(previous, {
      input: "12",
      value: numberBackend.fromNumber(12),
      format: { fontSize: 14 },
      spill: { kind: "anchor", width: 1, height: 1 },
    })).not.toBe(previous);

    expect(getStableCellData(previous, {
      input: "12",
      value: numberBackend.fromNumber(12),
      format: { fontSize: 13 },
      spill: { kind: "anchor", width: 2, height: 1 },
    })).not.toBe(previous);

    expect(getStableCellData(previous, {
      ...previous,
      hyperlink: { kind: "external", target: "https://example.com" },
    })).not.toBe(previous);

    expect(getStableCellData(previous, {
      ...previous,
      note: { author: "Ada", text: "Review" },
    })).not.toBe(previous);
  });
});
