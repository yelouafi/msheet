import {describe, expect, it} from "vitest";
import {normalizeWorksheetPrintSettings} from "../print-settings";

describe("worksheet print settings", () => {
  it("normalizes custom dimensions, margins, and percentage scaling", () => {
    expect(normalizeWorksheetPrintSettings({
      orientation: "landscape",
      paperSize: { kind: "custom", widthMm: 5, heightMm: 4_000 },
      margins: { kind: "custom", topMm: -4, rightMm: 12, bottomMm: 300, leftMm: 8 },
      scaling: { kind: "percentage", percentage: 999 },
      printGridlines: true,
      printHeadings: true,
    })).toEqual({
      orientation: "landscape",
      paperSize: { kind: "custom", widthMm: 25, heightMm: 2_000 },
      margins: { kind: "custom", topMm: 0, rightMm: 12, bottomMm: 250, leftMm: 8 },
      scaling: { kind: "percentage", percentage: 400 },
      printGridlines: true,
      printHeadings: true,
    });
  });

  it("normalizes, bounds, and de-duplicates print-area ranges", () => {
    expect(normalizeWorksheetPrintSettings({
      printArea: [
        { start: { row: 8, col: 6 }, end: { row: 2, col: 1 } },
        { start: { row: 2, col: 1 }, end: { row: 8, col: 6 } },
        { start: { row: -4, col: 2 }, end: { row: 99, col: 40 } },
      ],
    }, { rows: 10, cols: 8 }).printArea).toEqual([
      { start: { row: 2, col: 1 }, end: { row: 8, col: 6 } },
      { start: { row: 0, col: 2 }, end: { row: 9, col: 7 } },
    ]);
  });

  it("normalizes, bounds, sorts, and de-duplicates manual page breaks", () => {
    const settings = normalizeWorksheetPrintSettings({
      manualRowBreaks: [8, 2, 8, 0, -4, 99, Number.NaN],
      manualColumnBreaks: [6, 1, 3, 3, 40],
    }, { rows: 10, cols: 8 });
    expect(settings.manualRowBreaks).toEqual([2, 8]);
    expect(settings.manualColumnBreaks).toEqual([1, 3, 6]);
  });

  it("normalizes and bounds repeating title rows and columns", () => {
    const settings = normalizeWorksheetPrintSettings({
      repeatRows: { start: 8, end: 2 },
      repeatColumns: { start: -4, end: 40 },
    }, { rows: 10, cols: 8 });
    expect(settings.repeatRows).toEqual({ start: 2, end: 8 });
    expect(settings.repeatColumns).toEqual({ start: 0, end: 7 });
  });

  it("normalizes sparse header and footer fields and bounds custom text", () => {
    const settings = normalizeWorksheetPrintSettings({
      headerFooter: {
        header: {
          left: { kind: "workbook-name" },
          center: { kind: "text", text: "x".repeat(600) },
        },
        footer: {
          center: { kind: "page-number" },
          right: { kind: "page-count" },
        },
      },
    });
    expect(settings.headerFooter).toMatchObject({
      header: {
        left: { kind: "workbook-name" },
        center: { kind: "text" },
      },
      footer: {
        center: { kind: "page-number" },
        right: { kind: "page-count" },
      },
    });
    expect(settings.headerFooter?.header?.center).toEqual({
      kind: "text",
      text: "x".repeat(500),
    });
  });

});
