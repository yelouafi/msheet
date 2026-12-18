import {
  createOoxmlPackage,
  readOoxmlPackageGraph,
} from "@msheet/ooxml";
import {assertRootNamespaces} from "./fixtures/root-namespaces";
import { describe, expect, it } from "vitest";
import {
  decodeXlsxCoreWorkbook,
  encodeXlsxCoreWorkbook as encodeWorkbook,
  type XlsxCoreWorkbookRecord,
} from "../index";

// Apply the namespace contract to every feature package emitted by this suite.
function encodeXlsxCoreWorkbook(source: XlsxCoreWorkbookRecord) {
  const pkg = encodeWorkbook(source);
  assertRootNamespaces(pkg);
  return pkg;
}

// Literal export defaults: absence is emitted as an explicit Office palette and RGB black.
const emittedDefaults = {colorTheme: {colors: {lt1: "#ffffff", dk1: "#000000", lt2: "#e7e6e6", dk2: "#44546a", accent1: "#4472c4", accent2: "#ed7d31", accent3: "#a5a5a5", accent4: "#ffc000", accent5: "#5b9bd5", accent6: "#70ad47", hlink: "#0563c1", folHlink: "#954f72"}}, defaultFont: {family: "Calibri", size: 11, color: "#000000"}, defaultFontColor: "#000000"};

describe("XLSX core codec", () => {
  it("round-trips neutral workbook records through a valid OPC graph", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1904",
      calculationMode: "manual",
      fullCalculationOnLoad: false,
      customColors: ["#123456", "#abcdef"],
      styles: [{}, {
        numberFormat: "0.00",
        font: { bold: true, family: "Aptos", size: 12, color: "#123456" },
        fillColor: "#abcdef",
        alignment: { horizontal: "center", vertical: "middle", wrapText: true, indent: 1 },
        border: { bottom: { style: "double", color: "#654321" } },
      }],
      definedNames: [
        {
          name: "CoreValues",
          expression: "Core!$A$1:$A$5",
          comment: "Core input values",
        },
        {
          name: "LocalRate",
          expression: "0.2",
          localSheetIndex: 1,
          hidden: true,
        },
      ],
      sheets: [{
        name: "Core",
        visibility: "visible",
        showGridlines: false,
        frozenRows: 1,
        frozenColumns: 1,
        columns: [{ min: 0, max: 1, width: 14.25 }, { min: 2, max: 2, hidden: true }],
        rows: [{ index: 2, height: 21, hidden: true }],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: " repeated " } },
          { row: 1, col: 0, value: { kind: "string", value: " repeated " } },
          { row: 2, col: 0, value: { kind: "number", value: 12.5 }, styleIndex: 1 },
          { row: 2, col: 1, value: { kind: "boolean", value: true } },
          { row: 2, col: 2, value: { kind: "error", value: "#DIV/0!" } },
          { row: 3, col: 0, value: { kind: "date", value: "2026-08-18T00:00:00.000Z" } },
          {
            row: 4,
            col: 0,
            formula: { kind: "ordinary", expression: "A3*2" },
            value: { kind: "number", value: 25 },
          },
        ],
        merges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 2 } }],
      }, {
        name: "Archive",
        visibility: "very-hidden",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(graph.relationshipsBySource.get("xl/workbook.xml")?.relationships)
      .toHaveLength(5);
    expect(pkg.parts.has("xl/sharedStrings.xml")).toBe(true);
    expect(new TextDecoder().decode(pkg.parts.get("xl/workbook.xml")))
      .toContain('<workbookView activeTab="0"/>');
    expect(decoded.workbook).toEqual({...source, ...emittedDefaults, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true})), styles: [{}, {...source.styles[1], numberFormatId: 2}]});
    expect(decoded.warnings).toEqual([]);

  });

  it("selects the first visible worksheet in the exported workbook view", () => {
    const sheet = {
      showGridlines: true,
      frozenRows: 0,
      frozenColumns: 0,
      columns: [],
      rows: [],
      cells: [],
      merges: [],
    };
    const pkg = encodeXlsxCoreWorkbook({
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [
        { ...sheet, name: "Hidden", visibility: "hidden" },
        { ...sheet, name: "Visible", visibility: "visible" },
      ],
    });

    expect(new TextDecoder().decode(pkg.parts.get("xl/workbook.xml")))
      .toContain('<workbookView activeTab="1"/>');
  });

  it("round-trips embedded PNG, JPEG, and GIF worksheet images through drawing media parts", () => {
    const png = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
    const jpeg = Uint8Array.from([0xff, 0xd8, 0xff, 0xd9]);
    const gif = new TextEncoder().encode("GIF89a");
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Images",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        images: [{
          name: "Logo",
          zIndex: 1,
          anchor: { row: 1, col: 2, offsetX: 4, offsetY: 5, width: 120, height: 80 },
          contentType: "image/png",
          data: png,
          description: "Company logo",
          title: "Logo title",
        }, {
          name: "Photo",
          zIndex: 2,
          anchor: { row: 4, col: 1, offsetX: 0, offsetY: 0, width: 90, height: 60 },
          contentType: "image/jpeg",
          data: jpeg,
        }, {
          name: "Animation",
          zIndex: 3,
          anchor: { row: 7, col: 0, offsetX: 2, offsetY: 3, width: 40, height: 40 },
          contentType: "image/gif",
          data: gif,
        }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const drawingRelationships = graph.relationshipsBySource
      .get("xl/drawings/drawing1.xml")?.relationships ?? [];

    expect([...pkg.parts.keys()].filter((name) => name.startsWith("xl/media/"))).toEqual([
      "xl/media/image1.png",
      "xl/media/image2.jpeg",
      "xl/media/image3.gif",
    ]);
    expect(drawingRelationships.map((relationship) => relationship.type.split("/").slice(-1)[0]))
      .toEqual(["image", "image", "image"]);
    expect(decoded.workbook).toEqual({...source, ...emittedDefaults, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true}))});
    expect(decoded.warnings).toEqual([]);

    const croppedParts = new Map(pkg.parts);
    const drawingXml = new TextDecoder().decode(croppedParts.get("xl/drawings/drawing1.xml"));
    const croppedDrawingXml = drawingXml.replace(
      /<a:stretch\b[^>]*>/,
      (match) => (
        '<a:srcRect xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" l="10000"/>'
        + match
      ),
    );
    expect(croppedDrawingXml).not.toBe(drawingXml);
    croppedParts.set(
      "xl/drawings/drawing1.xml",
      new TextEncoder().encode(croppedDrawingXml),
    );
    const cropped = decodeXlsxCoreWorkbook(createOoxmlPackage(croppedParts));
    expect(cropped.workbook.sheets[0]?.images).toHaveLength(3);
    expect(cropped.warnings).toContainEqual(expect.objectContaining({
      code: "sheet-objects",
      message: expect.stringContaining("cropping"),
    }));
  });

  it("round-trips the eight base chart families through drawing and chart parts", () => {
    const chartTypes = [
      "column",
      "bar",
      "line",
      "area",
      "pie",
      "doughnut",
      "scatter",
      "bubble",
    ] as const;
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Charts",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Month" } },
          { row: 0, col: 1, value: { kind: "string", value: "Sales" } },
          { row: 0, col: 2, value: { kind: "string", value: "Size" } },
          { row: 1, col: 0, value: { kind: "number", value: 1 } },
          { row: 1, col: 1, value: { kind: "number", value: 10 } },
          { row: 1, col: 2, value: { kind: "number", value: 25 } },
          { row: 2, col: 0, value: { kind: "number", value: 2 } },
          { row: 2, col: 1, value: { kind: "number", value: 20 } },
          { row: 2, col: 2, value: { kind: "number", value: 100 } },
          { row: 3, col: 0, value: { kind: "number", value: 3 } },
          { row: 3, col: 1, value: { kind: "number", value: 15 } },
          { row: 3, col: 2, value: { kind: "number", value: 50 } },
        ],
        merges: [],
        charts: chartTypes.map((type, index) => ({
          name: `${type} chart`,
          zIndex: index + 1,
          anchor: {
            row: index * 2,
            col: 3,
            offsetX: 4,
            offsetY: 6,
            width: 360,
            height: 240,
          },
          type,
          source: {
            sheetIndex: 0,
            range: {
              start: { row: 0, col: 0 },
              end: { row: 3, col: type === "bubble" ? 2 : 1 },
            },
            orientation: "columns",
          },
          series: [{
            nameSource: { sheetIndex: 0, row: 0, col: 1 },
            ...(type === "scatter" || type === "bubble"
              ? {
                  xValuesSource: {
                    sheetIndex: 0,
                    range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
                  },
                }
              : {
                  categorySource: {
                    sheetIndex: 0,
                    range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
                  },
                }),
            ...(type === "bubble"
              ? {
                  bubbleSizeSource: {
                    sheetIndex: 0,
                    range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
                  },
                }
              : {}),
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
            },
          }],
          title: `${type} title`,
          showTitle: true,
          showLegend: true,
          legendPosition: "bottom",
          legendOverlay: false,
          showCategoryAxis: type !== "pie" && type !== "doughnut",
          showValueAxis: type !== "pie" && type !== "doughnut",
          showGridlines: type !== "pie" && type !== "doughnut",
          ...(index === 0
            ? {
                dataLabels: {
                  position: "outsideEnd" as const,
                  showCategoryName: true,
                  showLegendKey: false,
                  showPercentage: false,
                  showSeriesName: false,
                  showValue: true,
                },
              }
            : {}),
          blankCellMode: "gap",
          includeHiddenRows: false,
        })),
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const columnChartXml = new TextDecoder().decode(pkg.parts.get("xl/charts/chart1.xml"));

    expect(pkg.parts.has("xl/drawings/drawing1.xml")).toBe(true);
    expect(pkg.parts.has("xl/charts/chart8.xml")).toBe(true);
    expect(new TextDecoder().decode(pkg.parts.get("xl/charts/chart8.xml")))
      .toContain("<c:bubbleChart>");
    expect(new TextDecoder().decode(pkg.parts.get("xl/charts/chart8.xml")))
      .toContain("<c:bubbleSize><c:numRef>");
    expect(columnChartXml).toContain("<c:cat><c:numRef>");
    expect(columnChartXml).toContain("<c:numCache><c:formatCode>General</c:formatCode>");
    expect(graph.relationshipsBySource.get("xl/worksheets/sheet1.xml")?.relationships)
      .toEqual([expect.objectContaining({ type: expect.stringMatching(/\/drawing$/) })]);
    expect(graph.relationshipsBySource.get("xl/drawings/drawing1.xml")?.relationships)
      .toHaveLength(8);
    expect(decoded.workbook).toEqual({...source, ...emittedDefaults, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true}))});
    expect(decoded.warnings).toEqual([]);

    const normalizedParts = new Map(pkg.parts);
    const bubbleChartXml = new TextDecoder().decode(normalizedParts.get("xl/charts/chart8.xml"));
    const decodeBubbleMutation = (xml: string) => {
      const parts = new Map(normalizedParts);
      parts.set("xl/charts/chart8.xml", new TextEncoder().encode(xml));
      return decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
    };
    const normalized = decodeBubbleMutation(
      bubbleChartXml.replace('<c:bubbleScale val="100"/>', '<c:bubbleScale val="150"/>'),
    );
    expect(normalized.workbook.sheets[0]?.charts?.[7]?.type).toBe("bubble");
    const bubbleSizeLabels = decodeBubbleMutation(
      bubbleChartXml.replace(
        '<c:bubbleScale val="100"/>',
        '<c:dLbls><c:showBubbleSize val="1"/></c:dLbls><c:bubbleScale val="100"/>',
      ),
    );
    expect(bubbleSizeLabels.warnings).toContainEqual(expect.objectContaining({
      code: "charts",
      message: expect.stringMatching(/bubble-size data labels.*disabled/i),
      sheetName: "Charts",
    }));
    const normalizedBubbleLabelXml = new TextDecoder().decode(
      encodeXlsxCoreWorkbook(bubbleSizeLabels.workbook).parts.get("xl/charts/chart8.xml"),
    );
    expect(normalizedBubbleLabelXml).toContain('<c:showBubbleSize val="0"/>');
    expect(normalizedBubbleLabelXml).not.toContain('<c:showBubbleSize val="1"/>');
    const normalizedMessages = [
      normalized,
      decodeBubbleMutation(
        bubbleChartXml.replace(
          /<c:showNegBubbles\b[^>]*\/>/,
          '<c:showNegBubbles val="1"/>',
        ),
      ),
      decodeBubbleMutation(
        bubbleChartXml.replace(
          /<c:sizeRepresents\b[^>]*\/>/,
          '<c:sizeRepresents val="w"/>',
        ),
      ),
    ].flatMap((result) => result.warnings.map((warning) => warning.message));
    expect(normalizedMessages).toEqual(expect.arrayContaining([
      expect.stringMatching(/custom bubble scale/i),
      expect.stringMatching(/negative bubbles/i),
      expect.stringMatching(/width sizing/i),
    ]));
  });

  it("writes global category point styles to every Doughnut ring but only the first Pie series", () => {
    const categorySource = {
      sheetIndex: 0,
      range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
    };
    const chartSource = {
      sheetIndex: 0,
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
      orientation: "columns" as const,
    };
    const series = [1, 2].map((col) => ({
      categorySource,
      valuesSource: {
        sheetIndex: 0,
        range: { start: { row: 1, col }, end: { row: 2, col } },
      },
    }));
    const source: XlsxCoreWorkbookRecord = {
      calculationMode: "automatic",
      dateSystem: "1900",
      fullCalculationOnLoad: true,
      sheets: [{
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Category" } },
          { row: 0, col: 1, value: { kind: "string", value: "Inner" } },
          { row: 0, col: 2, value: { kind: "string", value: "Outer" } },
          { row: 1, col: 0, value: { kind: "string", value: "A" } },
          { row: 1, col: 1, value: { kind: "number", value: 10 } },
          { row: 1, col: 2, value: { kind: "number", value: 30 } },
          { row: 2, col: 0, value: { kind: "string", value: "B" } },
          { row: 2, col: 1, value: { kind: "number", value: 20 } },
          { row: 2, col: 2, value: { kind: "number", value: 40 } },
        ],
        charts: [{
          anchor: { col: 4, height: 240, offsetX: 0, offsetY: 0, row: 0, width: 360 },
          blankCellMode: "gap",
          categoryStyles: [{ fill: { color: "#ff0000" } }, { fill: { color: "#00ff00" } }],
          includeHiddenRows: false,
          name: "Rings",
          series,
          showCategoryAxis: false,
          showGridlines: false,
          showLegend: true,
          showTitle: true,
          showValueAxis: false,
          source: chartSource,
          type: "doughnut",
          zIndex: 1,
        }, {
          anchor: { col: 4, height: 240, offsetX: 0, offsetY: 0, row: 12, width: 360 },
          blankCellMode: "gap",
          categoryStyles: [{ fill: { color: "#ff0000" } }, { fill: { color: "#00ff00" } }],
          includeHiddenRows: false,
          name: "Pie",
          series,
          showCategoryAxis: false,
          showGridlines: false,
          showLegend: true,
          showTitle: true,
          showValueAxis: false,
          source: chartSource,
          type: "pie",
          zIndex: 2,
        }],
        columns: [],
        frozenColumns: 0,
        frozenRows: 0,
        merges: [],
        name: "Circular",
        rows: [],
        showGridlines: true,
        visibility: "visible",
      }],
      styles: [{}],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const doughnutXml = new TextDecoder().decode(pkg.parts.get("xl/charts/chart1.xml"));
    const pieXml = new TextDecoder().decode(pkg.parts.get("xl/charts/chart2.xml"));
    expect(doughnutXml.match(/<c:dPt>/g)).toHaveLength(4);
    expect(pieXml.match(/<c:dPt>/g)).toHaveLength(2);
    expect(decodeXlsxCoreWorkbook(pkg)).toMatchObject({
      warnings: [],
      workbook: {
        sheets: [{
          charts: [{
            categoryStyles: source.sheets[0]!.charts![0]!.categoryStyles,
            type: "doughnut",
          }, {
            categoryStyles: source.sheets[0]!.charts![1]!.categoryStyles,
            type: "pie",
          }],
        }],
      },
    });
  });

  it("writes fresh chart caches while keeping formulas as the durable chart source", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1904",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}, { numberFormat: "0.00" }],
      sheets: [{
        name: "Cache Data",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Cached chart" } },
          { row: 0, col: 1, value: { kind: "string", value: "Revenue" } },
          { row: 1, col: 0, value: { kind: "string", value: "Jan" } },
          { row: 1, col: 1, value: { kind: "number", value: 10 }, styleIndex: 1 },
          {
            row: 2,
            col: 1,
            value: { kind: "number", value: 15 },
            formula: { kind: "ordinary", expression: "B2+5" },
            styleIndex: 1,
          },
          { row: 3, col: 0, value: { kind: "string", value: "Mar" } },
          {
            row: 3,
            col: 1,
            value: { kind: "date", value: "1904-01-02T00:00:00.000Z" },
            styleIndex: 1,
          },
        ],
        merges: [],
        charts: [{
          name: "Cached chart",
          zIndex: 1,
          anchor: { row: 0, col: 3, offsetX: 0, offsetY: 0, width: 360, height: 240 },
          type: "line",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
            orientation: "columns",
          },
          series: [{
            nameSource: { sheetIndex: 0, row: 0, col: 1 },
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
            },
          }],
          titleSource: { sheetIndex: 0, row: 0, col: 0 },
          showTitle: true,
          showLegend: true,
          legendPosition: "right",
          legendOverlay: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          axes: {
            primaryValue: {
              title: { source: { sheetIndex: 0, row: 0, col: 1 } },
            },
          },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };

    const base = encodeXlsxCoreWorkbook(source);
    const chartXml = new TextDecoder().decode(base.parts.get("xl/charts/chart1.xml"));
    expect(chartXml).toContain('<c:date1904 val="1"/>');
    expect(chartXml).toContain("<c:strCache>");
    expect(chartXml).toContain("<c:numCache><c:formatCode>0.00</c:formatCode><c:ptCount val=\"3\"/>");
    expect(chartXml).toContain('<c:pt idx="0"><c:v>Jan</c:v></c:pt>');
    expect(chartXml).not.toContain('<c:pt idx="1"><c:v></c:v></c:pt>');
    expect(chartXml).toContain('<c:pt idx="2"><c:v>Mar</c:v></c:pt>');
    expect(chartXml).toContain('<c:pt idx="1"><c:v>15</c:v></c:pt>');
    expect(chartXml).toContain('<c:pt idx="2"><c:v>1</c:v></c:pt>');

    const staleXml = chartXml
      .replace('<c:v>Jan</c:v>', '<c:v>stale category</c:v>')
      .replace('<c:v>10</c:v>', '<c:v>999</c:v>');
    const stalePackage = createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/charts/chart1.xml"),
      ["xl/charts/chart1.xml", new TextEncoder().encode(staleXml)],
    ]);
    const decoded = decodeXlsxCoreWorkbook(stalePackage);
    expect(decoded.workbook).toEqual({...source, ...emittedDefaults, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true})), styles: [{}, {...source.styles[1], numberFormatId: 2}]});
    expect(decoded.warnings).toEqual([]);

    const refreshedXml = new TextDecoder().decode(
      encodeXlsxCoreWorkbook(decoded.workbook).parts.get("xl/charts/chart1.xml"),
    );
    expect(refreshedXml).toContain('<c:v>Jan</c:v>');
    expect(refreshedXml).toContain('<c:v>10</c:v>');
    expect(refreshedXml).not.toContain("stale category");
    expect(refreshedXml).not.toContain("<c:v>999</c:v>");
  });

  it("rejects malformed chart caches atomically", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Cache Data",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Category" } },
          { row: 0, col: 1, value: { kind: "number", value: 10 } },
          { row: 1, col: 0, value: { kind: "string", value: "Next" } },
          { row: 1, col: 1, value: { kind: "number", value: 20 } },
        ],
        merges: [],
        charts: [{
          name: "Cache validation",
          zIndex: 1,
          anchor: { row: 0, col: 3, offsetX: 0, offsetY: 0, width: 360, height: 240 },
          type: "column",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
            orientation: "columns",
          },
          series: [{
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
            },
          }],
          showTitle: false,
          showLegend: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replaceChart = (mutate: (xml: string) => string) => {
      const partName = "xl/charts/chart1.xml";
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replaceChart(
      (xml) => xml.replace('<c:pt idx="1"><c:v>Next</c:v></c:pt>', '<c:pt idx="0"><c:v>Next</c:v></c:pt>'),
    ))).toThrowError(/duplicate point indexes/i);
    expect(() => decodeXlsxCoreWorkbook(replaceChart(
      (xml) => xml.replace('<c:v>10</c:v>', '<c:v>not-a-number</c:v>'),
    ))).toThrowError(/numeric chart cache value is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replaceChart(
      (xml) => xml.replace('<c:ptCount val="2"/><c:pt idx="0"><c:v>Category', '<c:ptCount val="0"/><c:pt idx="0"><c:v>Category'),
    ))).toThrowError(/outside its point count/i);
  });

  it("round-trips chart styling, markers, labels, and detailed primary axes", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Styled Charts",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        charts: [{
          name: "Styled line chart",
          zIndex: 1,
          anchor: { row: 1, col: 4, offsetX: 8, offsetY: 10, width: 480, height: 300 },
          type: "line",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
            orientation: "columns",
          },
          series: [{
            nameSource: { sheetIndex: 0, row: 0, col: 1 },
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
            },
            style: {
              fill: { color: "#dbeafe", transparency: 0.25 },
              line: { color: "#2563eb", width: 2.5, dash: "dashDot", transparency: 0.1 },
              marker: {
                shape: "diamond",
                size: 11,
                fill: { color: "#f59e0b", transparency: 0.2 },
                line: { color: "#78350f", width: 1.5, dash: "solid" },
              },
            },
          }],
          title: "Styled revenue",
          titleOverlay: true,
          titleStyle: {
            bold: true,
            color: "#1e3a8a",
            fontFamily: "Aptos Display",
            fontSize: 16,
            italic: true,
          },
          showTitle: true,
          showLegend: true,
          legendPosition: "top",
          legendOverlay: true,
          legendStyle: { bold: true, color: "#334155", fontFamily: "Aptos", fontSize: 10 },
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          dataLabels: {
            position: "center",
            showCategoryName: true,
            showLegendKey: false,
            showPercentage: false,
            showSeriesName: true,
            showValue: true,
            numberFormat: "0.0",
            separator: " | ",
            style: { bold: true, color: "#111827", fontFamily: "Aptos", fontSize: 9 },
          },
          axes: {
            primaryCategory: {
              axisType: "date",
              crossesAt: "maximum",
              labelRotation: -30,
              majorUnit: 7,
              maximum: 60,
              minimum: 1,
              minorUnit: 1,
              numberFormat: "mmm-yy",
              position: "top",
              reverse: true,
              title: {
                text: "Period",
                style: { bold: true, color: "#475569", fontFamily: "Aptos", fontSize: 11 },
              },
            },
            primaryValue: {
              crossesAt: 1,
              labelRotation: 15,
              logarithmic: true,
              logBase: 10,
              majorGridlines: {
                line: { color: "#94a3b8", width: 0.75, dash: "dot", transparency: 0.3 },
              },
              majorUnit: 10,
              maximum: 100,
              minimum: 1,
              minorGridlines: {
                line: { color: "#cbd5e1", width: 0.5, dash: "dash" },
              },
              minorUnit: 1,
              numberFormat: "$0.00",
              position: "right",
              reverse: true,
              title: {
                text: "Revenue",
                style: { italic: true, color: "#0f172a", fontFamily: "Aptos", fontSize: 11 },
              },
            },
          },
          categoryStyles: [
            { fill: { color: "#ef4444" }, line: { color: "#7f1d1d", width: 1 } },
            { fill: { color: "#22c55e" }, line: { color: "#14532d", width: 1 } },
          ],
          chartAreaStyle: {
            fill: { color: "#ffffff" },
            line: { color: "#64748b", width: 1 },
          },
          plotAreaStyle: {
            fill: { color: "#f8fafc", transparency: 0.1 },
            line: { color: "#cbd5e1", width: 0.5, dash: "dot" },
          },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(decoded.workbook).toEqual({...source, ...emittedDefaults, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true}))});
    expect(decoded.warnings).toEqual([]);

    const chartXml = new TextDecoder().decode(pkg.parts.get("xl/charts/chart1.xml"));
    const withoutPlotVisOnly = chartXml.replace(/<c:plotVisOnly\b[^>]*\/>/, "");
    expect(withoutPlotVisOnly).not.toBe(chartXml);
    const defaultedPackage = createOoxmlPackage([
      ...[...pkg.parts].filter(([name]) => name !== "xl/charts/chart1.xml"),
      ["xl/charts/chart1.xml", new TextEncoder().encode(withoutPlotVisOnly)],
    ]);

    expect(
      decodeXlsxCoreWorkbook(defaultedPackage).workbook.sheets[0]?.charts?.[0]
        ?.includeHiddenRows,
    ).toBe(false);
  });

  it("resolves theme-linked chart colors and tint/shade transforms to concrete RGB", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Theme Chart",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Category" } },
          { row: 0, col: 1, value: { kind: "string", value: "Revenue" } },
          { row: 1, col: 0, value: { kind: "string", value: "Jan" } },
          { row: 1, col: 1, value: { kind: "number", value: 10 } },
        ],
        merges: [],
        charts: [{
          name: "Theme chart",
          zIndex: 1,
          anchor: { row: 0, col: 3, offsetX: 0, offsetY: 0, width: 360, height: 240 },
          type: "column",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
            orientation: "columns",
          },
          series: [{
            nameSource: { sheetIndex: 0, row: 0, col: 1 },
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
            },
            style: {
              fill: { color: "#111111" },
              line: { color: "#222222" },
            },
          }],
          title: "Revenue",
          titleStyle: { color: "#333333" },
          showTitle: true,
          showLegend: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          chartAreaStyle: { fill: { color: "#444444" } },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const themeXml = `<?xml version="1.0" encoding="UTF-8"?>
      <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Chart Theme">
        <a:themeElements><a:clrScheme name="Chart Theme">
          <a:dk1><a:srgbClr val="101010"/></a:dk1>
          <a:lt1><a:srgbClr val="FEFEFE"/></a:lt1>
          <a:dk2><a:srgbClr val="202020"/></a:dk2>
          <a:lt2><a:srgbClr val="EEEEEE"/></a:lt2>
          <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
          <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
          <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
          <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
          <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
          <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
          <a:hlink><a:srgbClr val="0000FF"/></a:hlink>
          <a:folHlink><a:srgbClr val="800080"/></a:folHlink>
        </a:clrScheme></a:themeElements>
      </a:theme>`;
    const chartXml = new TextDecoder().decode(base.parts.get("xl/charts/chart1.xml"))
      .replace('<a:srgbClr val="111111"/>', '<a:schemeClr val="accent1"><a:tint val="20000"/></a:schemeClr>')
      .replace('<a:srgbClr val="222222"/>', '<a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr>')
      .split('<a:srgbClr val="333333"/>').join('<a:schemeClr val="accent2"><a:tint val="40000"/></a:schemeClr>')
      .replace('<a:srgbClr val="444444"/>', '<a:schemeClr val="tx1"/>');
    expect(chartXml.match(/<a:schemeClr\b/g)).toHaveLength(5);
    const themedPackage = createOoxmlPackage([
      ...[...base.parts].filter(([name]) => (
        name !== "xl/charts/chart1.xml"
        && name !== "xl/theme/theme1.xml"
      )),
      ["xl/charts/chart1.xml", new TextEncoder().encode(chartXml)],
      ["xl/theme/theme1.xml", new TextEncoder().encode(themeXml)],
    ]);

    const decoded = decodeXlsxCoreWorkbook(themedPackage);
    expect(decoded.workbook.sheets[0]?.charts?.[0]).toMatchObject({
      titleStyle: { color: "#f4b183" },
      series: [{
        style: {
          fill: { color: "#698ed0" },
          line: { color: "#223962" },
        },
      }],
      chartAreaStyle: { fill: { color: "#101010" } },
    });
    expect(decoded.warnings).toContainEqual(expect.objectContaining({
      code: "charts",
      sheetName: "Theme Chart",
    }));
    const normalizedXml = new TextDecoder().decode(
      encodeXlsxCoreWorkbook(decoded.workbook).parts.get("xl/charts/chart1.xml"),
    );
    expect(normalizedXml).not.toContain("schemeClr");
    expect(normalizedXml).toContain('<a:srgbClr val="698ED0"/>');
    expect(normalizedXml).toContain('<a:srgbClr val="223962"/>');
    expect(() => decodeXlsxCoreWorkbook(createOoxmlPackage([
      ...[...themedPackage.parts].filter(([name]) => name !== "xl/charts/chart1.xml"),
      [
        "xl/charts/chart1.xml",
        new TextEncoder().encode(chartXml.replace('a:tint val="20000"', 'a:tint val="100001"')),
      ],
    ]))).toThrowError(/chart color tint is invalid/i);
  });

  it("resolves system and preset chart colors with luminance transforms", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "DrawingML Colors",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Category" } },
          { row: 0, col: 1, value: { kind: "string", value: "Value" } },
          { row: 1, col: 0, value: { kind: "string", value: "A" } },
          { row: 1, col: 1, value: { kind: "number", value: 10 } },
        ],
        merges: [],
        charts: [{
          name: "DrawingML colors",
          zIndex: 1,
          anchor: { row: 0, col: 3, offsetX: 0, offsetY: 0, width: 360, height: 240 },
          type: "column",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
            orientation: "columns",
          },
          series: [{
            nameSource: { sheetIndex: 0, row: 0, col: 1 },
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
            },
            style: {
              fill: { color: "#111111" },
              line: { color: "#222222" },
            },
          }],
          title: "Colors",
          titleStyle: { color: "#333333" },
          showTitle: true,
          showLegend: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          chartAreaStyle: { fill: { color: "#444444" } },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const originalChartXml = new TextDecoder().decode(base.parts.get("xl/charts/chart1.xml"));
    const drawingMlColorXml = originalChartXml
      .replace(
        '<a:srgbClr val="111111"/>',
        '<a:sysClr val="windowText" lastClr="808080"><a:lumMod val="50000"/>'
          + '<a:lumOff val="25000"/></a:sysClr>',
      )
      .replace(
        '<a:srgbClr val="222222"/>',
        '<a:prstClr val="red"><a:lumOff val="25000"/></a:prstClr>',
      )
      .split('<a:srgbClr val="333333"/>').join('<a:prstClr val="tomato"/>')
      .replace(
        '<a:srgbClr val="444444"/>',
        '<a:sysClr val="windowText"><a:lumOff val="25%"/></a:sysClr>',
      );
    expect(drawingMlColorXml).not.toBe(originalChartXml);
    expect(drawingMlColorXml).toContain('<a:sysClr val="windowText" lastClr="808080">');
    expect(drawingMlColorXml).toContain('<a:prstClr val="tomato"/>');
    const withChartXml = (xml: string) => createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/charts/chart1.xml"),
      ["xl/charts/chart1.xml", new TextEncoder().encode(xml)],
    ]);

    const decoded = decodeXlsxCoreWorkbook(withChartXml(drawingMlColorXml));
    expect(decoded.workbook.sheets[0]?.charts?.[0]).toMatchObject({
      titleStyle: { color: "#ff6347" },
      series: [{
        style: {
          fill: { color: "#808080" },
          line: { color: "#ff8080" },
        },
      }],
      chartAreaStyle: { fill: { color: "#404040" } },
    });
    expect(decoded.warnings).toContainEqual(expect.objectContaining({
      code: "charts",
      sheetName: "DrawingML Colors",
    }));
    const normalizedXml = new TextDecoder().decode(
      encodeXlsxCoreWorkbook(decoded.workbook).parts.get("xl/charts/chart1.xml"),
    );
    expect(normalizedXml).not.toMatch(/<a:(?:sysClr|prstClr|lumMod|lumOff)\b/);
    expect(normalizedXml).toContain('<a:srgbClr val="404040"/>');
    expect(normalizedXml).toContain('<a:srgbClr val="808080"/>');
    expect(normalizedXml).toContain('<a:srgbClr val="FF8080"/>');
    expect(normalizedXml).toContain('<a:srgbClr val="FF6347"/>');
    expect(() => decodeXlsxCoreWorkbook(withChartXml(
      drawingMlColorXml.replace('a:lumMod val="50000"', 'a:lumMod val="not-a-percentage"'),
    ))).toThrowError(/chart color lumMod is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(withChartXml(
      drawingMlColorXml.replace('lastClr="808080"', 'lastClr="not-rgb"'),
    ))).toThrowError(/chart color is invalid/i);
    const overModulated = decodeXlsxCoreWorkbook(withChartXml(
      drawingMlColorXml.split('<a:prstClr val="tomato"/>').join(
        '<a:prstClr val="tomato"><a:lumMod val="200000"/></a:prstClr>',
      ),
    ));
    expect(overModulated.workbook.sheets[0]?.charts?.[0]?.titleStyle?.color).toBe("#ffffff");
    const unsupportedPreset = decodeXlsxCoreWorkbook(withChartXml(
      drawingMlColorXml.split('<a:prstClr val="tomato"/>').join(
        '<a:prstClr val="toString"/>',
      ),
    ));
    expect(unsupportedPreset.workbook.sheets[0]?.charts?.[0]?.titleStyle?.color).toBeUndefined();
  });

  it("normalizes chart gradients and patterns to representative durable fills", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Advanced Fills",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Category" } },
          { row: 0, col: 1, value: { kind: "string", value: "Value" } },
          { row: 1, col: 0, value: { kind: "string", value: "A" } },
          { row: 1, col: 1, value: { kind: "number", value: 10 } },
        ],
        merges: [],
        charts: [{
          name: "Advanced fills",
          zIndex: 1,
          anchor: { row: 0, col: 3, offsetX: 0, offsetY: 0, width: 360, height: 240 },
          type: "column",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
            orientation: "columns",
          },
          series: [{
            nameSource: { sheetIndex: 0, row: 0, col: 1 },
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
            },
            style: { fill: { color: "#111111" } },
          }],
          showTitle: false,
          showLegend: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          chartAreaStyle: { fill: { color: "#444444" } },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const originalChartXml = new TextDecoder().decode(base.parts.get("xl/charts/chart1.xml"));
    const advancedChartXml = originalChartXml
      .replace(
        /<a:solidFill\b[^>]*><a:srgbClr val="111111"\/><\/a:solidFill>/,
        '<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:gsLst>'
          + '<a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>'
          + '<a:gs pos="100000"><a:srgbClr val="0000FF"><a:alpha val="50000"/></a:srgbClr></a:gs>'
          + '</a:gsLst><a:lin ang="0" scaled="1"/></a:gradFill>',
      )
      .replace(
        /<a:solidFill\b[^>]*><a:srgbClr val="444444"\/><\/a:solidFill>/,
        '<a:pattFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" prst="pct25">'
          + '<a:fgClr><a:srgbClr val="000000"/></a:fgClr>'
          + '<a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr>'
          + '</a:pattFill>',
    );
    expect(advancedChartXml).not.toBe(originalChartXml);
    expect(advancedChartXml).toMatch(/<a:gradFill\b/);
    expect(advancedChartXml).toMatch(/<a:pattFill\b[^>]*\bprst="pct25"/);
    const withChartXml = (xml: string) => createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/charts/chart1.xml"),
      ["xl/charts/chart1.xml", new TextEncoder().encode(xml)],
    ]);

    const decoded = decodeXlsxCoreWorkbook(withChartXml(advancedChartXml));
    expect(decoded.workbook.sheets[0]?.charts?.[0]).toMatchObject({
      series: [{ style: { fill: { color: "#800080", transparency: 0.25 } } }],
      chartAreaStyle: { fill: { color: "#bfbfbf" } },
    });
    expect(decoded.warnings).toContainEqual(expect.objectContaining({
      code: "charts",
      message: expect.stringMatching(/gradient or pattern fill.*representative solid RGB/i),
    }));
    const normalizedXml = new TextDecoder().decode(
      encodeXlsxCoreWorkbook(decoded.workbook).parts.get("xl/charts/chart1.xml"),
    );
    expect(normalizedXml).not.toMatch(/<(?:a:gradFill|a:pattFill)\b/);
    expect(normalizedXml).toContain(
      '<a:srgbClr val="800080"><a:alpha val="75000"/></a:srgbClr>',
    );
    expect(normalizedXml).toContain('<a:srgbClr val="BFBFBF"/>');
    expect(() => decodeXlsxCoreWorkbook(withChartXml(
      advancedChartXml.replace('a:gs pos="100000"', 'a:gs pos="100001"'),
    ))).toThrowError(/gradient-stop position is invalid/i);
  });

  it("round-trips combo series and detailed secondary axes without reordering series", () => {
    const categorySource = {
      sheetIndex: 0,
      range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
    } as const;
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Combo Data",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        charts: [{
          name: "Revenue mix",
          zIndex: 1,
          anchor: { row: 1, col: 6, offsetX: 8, offsetY: 10, width: 520, height: 320 },
          type: "column",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 4 } },
            orientation: "columns",
          },
          series: [
            {
              nameSource: { sheetIndex: 0, row: 0, col: 1 },
              categorySource,
              valuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
              },
            },
            {
              chartType: "area",
              nameSource: { sheetIndex: 0, row: 0, col: 2 },
              categorySource,
              valuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
              },
              style: { fill: { color: "#bfdbfe", transparency: 0.25 } },
            },
            {
              axisGroup: "secondary",
              chartType: "line",
              nameSource: { sheetIndex: 0, row: 0, col: 3 },
              categorySource,
              valuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
              },
              style: {
                line: { color: "#7c3aed", dash: "dash", width: 2 },
                marker: { shape: "circle", size: 8 },
              },
            },
            {
              axisGroup: "secondary",
              nameSource: { sheetIndex: 0, row: 0, col: 4 },
              categorySource,
              valuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 4 }, end: { row: 3, col: 4 } },
              },
            },
          ],
          title: "Revenue and margin",
          showTitle: true,
          showLegend: true,
          legendPosition: "bottom",
          legendOverlay: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          axes: {
            primaryValue: { maximum: 500, minimum: 0, numberFormat: "$0" },
            secondaryCategory: {
              labelRotation: -45,
              reverse: true,
              title: { text: "Secondary periods" },
            },
            secondaryValue: {
              majorGridlines: {
                line: { color: "#d1d5db", dash: "dot", width: 0.5 },
              },
              majorUnit: 0.25,
              maximum: 1,
              minimum: 0,
              numberFormat: "0%",
              title: { text: "Margin and target" },
            },
          },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const chartXml = new TextDecoder().decode(pkg.parts.get("xl/charts/chart1.xml"));
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(chartXml.match(/<c:(?:bar|area|line)Chart>/g)).toEqual([
      "<c:barChart>",
      "<c:areaChart>",
      "<c:barChart>",
      "<c:lineChart>",
    ]);
    expect(chartXml.match(/<c:(?:cat|date|val)Ax>/g)).toHaveLength(4);
    expect(decoded.workbook).toEqual({...source, ...emittedDefaults, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true}))});
    expect(decoded.warnings).toEqual([]);
  });

  it("round-trips dual-axis scatter series with independent numeric axes", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Scatter Data",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        charts: [{
          name: "Dual scatter",
          zIndex: 1,
          anchor: { row: 1, col: 5, offsetX: 4, offsetY: 6, width: 480, height: 300 },
          type: "scatter",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
            orientation: "columns",
          },
          series: [
            {
              nameSource: { sheetIndex: 0, row: 0, col: 1 },
              xValuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
              },
              valuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
              },
            },
            {
              axisGroup: "secondary",
              nameSource: { sheetIndex: 0, row: 0, col: 2 },
              xValuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
              },
              valuesSource: {
                sheetIndex: 0,
                range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
              },
            },
          ],
          showTitle: false,
          showLegend: true,
          legendPosition: "right",
          legendOverlay: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
          axes: {
            primaryCategory: { majorUnit: 5, maximum: 10, minimum: 0 },
            primaryValue: { majorUnit: 50, maximum: 100, minimum: 0 },
            secondaryCategory: { majorUnit: 100, maximum: 300, minimum: 100 },
            secondaryValue: { majorUnit: 0.5, maximum: 1, minimum: 0 },
          },
          blankCellMode: "gap",
          includeHiddenRows: false,
        }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const chartXml = new TextDecoder().decode(pkg.parts.get("xl/charts/chart1.xml"));
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(chartXml.match(/<c:scatterChart>/g)).toHaveLength(2);
    expect(chartXml.match(/<c:valAx>/g)).toHaveLength(4);
    expect(decoded.workbook).toEqual({...source, ...emittedDefaults, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true}))});
    expect(decoded.warnings).toEqual([]);
  });

  it("rejects malformed drawing relationships, anchors, and chart formulas", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Charts",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        charts: [{
          name: "Chart 1",
          zIndex: 1,
          anchor: { row: 0, col: 3, offsetX: 0, offsetY: 0, width: 360, height: 240 },
          type: "column",
          source: {
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
            orientation: "columns",
          },
          series: [{
            categorySource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
            },
            valuesSource: {
              sheetIndex: 0,
              range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
            },
          }],
          showTitle: false,
          showLegend: false,
          showCategoryAxis: true,
          showValueAxis: true,
          showGridlines: true,
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replacePart = (partName: string, mutate: (xml: string) => string) => {
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/drawings/drawing1.xml",
      (xml) => xml.replace('r:id="rId1"', 'r:id="rId404"'),
    ))).toThrowError(/invalid relationship/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/drawings/drawing1.xml",
      (xml) => xml.replace("<xdr:col>3</xdr:col>", "<xdr:col>16384</xdr:col>"),
    ))).toThrowError(/outside the worksheet grid/i);
    const unsupportedFormula = decodeXlsxCoreWorkbook(replacePart(
      "xl/charts/chart1.xml",
      (xml) => xml.replace(/(<c:f>)[^<]+(<\/c:f>)/, "$1SUM(Charts!A1:A3)$2"),
    ));
    expect(unsupportedFormula.workbook.sheets[0]?.charts).toBeUndefined();
    expect(unsupportedFormula.warnings).toContainEqual(expect.objectContaining({
      code: "charts",
      sheetName: "Charts",
    }));
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/charts/chart1.xml",
      (xml) => xml.replace(
        /(<c:f>)[^<]+(<\/c:f>)/,
        (_match, open, close) => `${open}'Charts'!$XFE$1${close}`,
      ),
    ))).toThrowError(/invalid worksheet range/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/charts/chart1.xml",
      (xml) => xml.replace(
        "<c:cat>",
        '<c:spPr><a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:srgbClr val="not-rgb"/></a:solidFill></c:spPr><c:cat>',
      ),
    ))).toThrowError(/chart color is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/charts/chart1.xml",
      (xml) => xml.replace(
        '<c:orientation val="minMax"/>',
        '<c:orientation val="minMax"/><c:logBase val="1"/>',
      ),
    ))).toThrowError(/chart logarithm base is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/charts/chart1.xml",
      (xml) => xml.replace(
        /(<c:barChart>[\s\S]*?<c:axId val=")(\d+)("\/>[\s\S]*?<c:axId val=")(\d+)("\/>)/,
        (_match, first, firstId, middle, _secondId, last) => (
          `${first}${firstId}${middle}4294967295${last}`
        ),
      ),
    ))).toThrowError(/chart group references a missing axis/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/charts/chart1.xml",
      (xml) => xml.replace(
        /(<c:catAx>[\s\S]*?<c:axId val=")(\d+)("[\s\S]*?<c:crossAx val=")(\d+)(")/,
        (_match, first, axisId, middle, _crossAxisId, last) => (
          `${first}${axisId}${middle}${axisId}${last}`
        ),
      ),
    ))).toThrowError(/inconsistent crossing references/i);
    const chart = source.sheets[0]!.charts![0]!;
    const withLogBase = (logBase: number): XlsxCoreWorkbookRecord => ({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        charts: [{
          ...chart,
          axes: { primaryValue: { logarithmic: true, logBase } },
        }],
      }],
    });
    expect(() => encodeXlsxCoreWorkbook(withLogBase(1.5)))
      .toThrowError(/chart logarithm base is invalid/i);
    expect(() => encodeXlsxCoreWorkbook(withLogBase(1_001)))
      .toThrowError(/chart logarithm base is invalid/i);
    for (const validBase of [2, 1_000]) {
      expect(decodeXlsxCoreWorkbook(
        encodeXlsxCoreWorkbook(withLogBase(validBase)),
      ).workbook.sheets[0]?.charts?.[0]?.axes?.primaryValue).toMatchObject({
        logarithmic: true,
        logBase: validBase,
      });
    }
    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        charts: [{
          ...chart,
          series: [{ ...chart.series[0]!, chartType: "scatter" }],
        }],
      }],
    })).toThrowError(/scatter overlay must use secondary axes/i);
  });

  it("round-trips worksheet filters and SpreadsheetML table definition parts", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Tables",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        autoFilter: {
          range: { start: { row: 0, col: 4 }, end: { row: 3, col: 5 } },
          columns: [],
        },
        tables: [{
          id: 7,
          name: "SalesData",
          range: { start: { row: 0, col: 0 }, end: { row: 4, col: 2 } },
          hasHeaders: true,
          showTotals: true,
          showFilterButtons: true,
          autoFilter: {
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
            columns: [],
          },
          columns: [
            { id: 1, name: "Item" },
            {
              id: 2,
              name: "Amount",
              calculatedFormula: "[@Qty]*2",
              totalFunction: "sum",
            },
            {
              id: 3,
              name: "Qty",
              totalFunction: "custom",
              totalFormula: "COUNTIF(SalesData[Qty],\">0\")",
            },
          ],
          style: {
            name: "TableStyleMedium2",
            firstColumn: true,
            lastColumn: false,
            bandedRows: true,
            bandedColumns: false,
          },
        }],
        hyperlinks: [{
          range: { start: { row: 0, col: 4 }, end: { row: 0, col: 4 } },
          externalTarget: "https://example.com/table-help",
        }],
        notes: [{ row: 0, col: 5, author: "Ada", text: "Table note" }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(pkg.parts.has("xl/tables/table1.xml")).toBe(true);
    expect(pkg.parts.has("xl/worksheets/_rels/sheet1.xml.rels")).toBe(true);
    expect(graph.relationshipsBySource.get("xl/worksheets/sheet1.xml")?.relationships)
      .toEqual([
        expect.objectContaining({
          id: "rId1",
          type: expect.stringMatching(/\/table$/),
        }),
        expect.objectContaining({
          id: "rId2",
          type: expect.stringMatching(/\/hyperlink$/),
          targetMode: "external",
        }),
        expect.objectContaining({
          id: "rId3",
          type: expect.stringMatching(/\/comments$/),
        }),
        expect.objectContaining({
          id: "rId4",
          type: expect.stringMatching(/\/vmlDrawing$/),
        }),
      ]);
    expect(decoded.workbook).toEqual({...source, ...emittedDefaults, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true}))});
    expect(decoded.warnings).toEqual([]);
  });

  it("round-trips external, range, and named-range hyperlink records", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      definedNames: [{ name: "NamedTarget", expression: "'Other Sheet'!$A$1" }],
      sheets: [{
        name: "Links",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [
          { row: 0, col: 0, value: { kind: "string", value: "Open docs" } },
          { row: 1, col: 1, value: { kind: "string", value: "Jump to range" } },
        ],
        merges: [],
        hyperlinks: [{
          range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
          externalTarget: "https://example.com/docs?from=msheet",
          location: "overview",
          tooltip: "Documentation",
          display: "Docs metadata",
        }, {
          range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
          location: "'Other Sheet'!$C$3:$D$4",
        }, {
          range: { start: { row: 2, col: 2 }, end: { row: 2, col: 2 } },
          location: "NamedTarget",
          tooltip: "Named destination",
        }],
      }, {
        name: "Other Sheet",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const sheetXml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));

    expect(graph.relationshipsBySource.get("xl/worksheets/sheet1.xml")?.relationships)
      .toEqual([expect.objectContaining({
        id: "rId1",
        type: expect.stringMatching(/\/hyperlink$/),
        target: "https://example.com/docs?from=msheet",
        targetMode: "external",
      })]);
    expect(sheetXml).toMatch(/<hyperlink\b[^>]*\bdisplay="Docs metadata"[^>]*\blocation="overview"[^>]*\bref="A1"[^>]*\btooltip="Documentation"[^>]*\br:id="rId1"\/>/);
    expect(decoded.workbook).toEqual({...source, ...emittedDefaults, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true}))});
    expect(decoded.warnings).toEqual([]);
  });

  it("rejects malformed or ambiguous worksheet hyperlinks", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Links",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        hyperlinks: [{
          range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
          externalTarget: "https://example.com",
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replaceWorksheet = (mutate: (xml: string) => string) => {
      const partName = "xl/worksheets/sheet1.xml";
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };
    const relationshipPartName = "xl/worksheets/_rels/sheet1.xml.rels";
    const relationshipXml = new TextDecoder().decode(base.parts.get(relationshipPartName));
    const internalRelationshipXml = relationshipXml
      .replace('Target="https://example.com"', 'Target="#A2"')
      .replace(' TargetMode="External"', "");
    expect(internalRelationshipXml).not.toBe(relationshipXml);
    const internalRelationship = decodeXlsxCoreWorkbook(createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== relationshipPartName),
      [relationshipPartName, new TextEncoder().encode(internalRelationshipXml)],
    ]));
    expect(internalRelationship.workbook.sheets[0]!.hyperlinks).toEqual([{
      range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
      location: "A2",
    }]);

    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace(/(<hyperlink\b[^>]*\bref=")A1("[^>]*>)/, "$1A0$2"),
    ))).toThrowError(/hyperlink range is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('r:id="rId1"', 'r:id="rId404"'),
    ))).toThrowError(/invalid relationship id/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        hyperlinks: [
          source.sheets[0]!.hyperlinks![0]!,
          {
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
            location: "A2",
          },
        ],
      }],
    })).toThrowError(/overlapping hyperlink ranges/i);
  });

  it("round-trips plain single-author notes through comments and legacy VML parts", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Notes",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [{ row: 0, col: 0, value: { kind: "string", value: "Cell text" } }],
        merges: [],
        notes: [{
          row: 0,
          col: 0,
          author: "Ada",
          text: "First line\nSecond line",
        }, {
          row: 3,
          col: 2,
          author: "Lin",
          text: "",
        }],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const worksheetXml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
    const commentsXml = new TextDecoder().decode(pkg.parts.get("xl/comments1.xml"));

    expect(pkg.parts.has("xl/drawings/vmlDrawing1.vml")).toBe(true);
    expect(worksheetXml).toMatch(/<legacyDrawing\b[^>]*r:id="rId2"\/>/);
    expect(commentsXml).toContain("<author>Ada</author><author>Lin</author>");
    expect(graph.relationshipsBySource.get("xl/worksheets/sheet1.xml")?.relationships)
      .toEqual([
        expect.objectContaining({ id: "rId1", type: expect.stringMatching(/\/comments$/) }),
        expect.objectContaining({ id: "rId2", type: expect.stringMatching(/\/vmlDrawing$/) }),
      ]);
    expect(decoded.workbook).toEqual({...source, ...emittedDefaults, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true}))});
    expect(decoded.warnings).toEqual([]);
  });

  it("rejects malformed threaded-comment packages and warns on extensions", () => {
    const adaId = "11111111-1111-4111-8111-111111111111";
    const linId = "22222222-2222-4222-8222-222222222222";
    const rootId = "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa";
    const mentionId = "cccccccc-cccc-4ccc-8ccc-cccccccccccc";
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      commentPersons: [
        { id: adaId, displayName: "Ada" },
        { id: linId, displayName: "Lin" },
      ],
      sheets: [{
        name: "Review",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        threadedComments: [{
          row: 0,
          col: 0,
          id: rootId,
          personId: adaId,
          createdAt: "2026-08-19T10:00:00.000Z",
          text: "Ask Lin",
          mentions: [{ id: mentionId, personId: linId, startIndex: 4, length: 3 }],
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replacePart = (partName: string, mutate: (xml: string) => string) => (
      createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(mutate(
          new TextDecoder().decode(base.parts.get(partName)),
        ))],
      ])
    );

    expect(() => decodeXlsxCoreWorkbook(createOoxmlPackage(
      [...base.parts].filter(([name]) => name !== "xl/persons/person.xml"),
    ))).toThrowError(/missing part/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/persons/person.xml",
      (xml) => xml.replace(`{${linId.toUpperCase()}}`, `{${adaId.toUpperCase()}}`),
    ))).toThrowError(/duplicate comment participant/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/threadedComments/threadedComment1.xml",
      (xml) => xml.replace('startIndex="4"', 'startIndex="99"'),
    ))).toThrowError(/mention is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/threadedComments/threadedComment1.xml",
      (xml) => xml.replace(`personId="{${adaId.toUpperCase()}}"`, 'personId="{99999999-9999-4999-8999-999999999999}"'),
    ))).toThrowError(/missing participant/i);

    const withExtension = decodeXlsxCoreWorkbook(replacePart(
      "xl/threadedComments/threadedComment1.xml",
      (xml) => xml.replace("</ThreadedComments>", "<extLst/></ThreadedComments>"),
    ));
    expect(withExtension.warnings).toContainEqual(expect.objectContaining({
      code: "notes",
      sheetName: "Review",
    }));
  });

  it("round-trips practical print setup and local print defined names", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Print & Review",
        visibility: "visible",
        tabColor: "#123456",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        printSettings: {
          orientation: "landscape",
          paperSize: { kind: "custom", widthMm: 210.5, heightMm: 297.5 },
          margins: {
            kind: "custom",
            topMm: 12.7,
            rightMm: 6.35,
            bottomMm: 19.05,
            leftMm: 25.4,
          },
          scaling: { kind: "fit-page" },
          printGridlines: true,
          printHeadings: true,
          printArea: [
            { start: { row: 0, col: 0 }, end: { row: 8, col: 3 } },
            { start: { row: 10, col: 5 }, end: { row: 12, col: 6 } },
          ],
          manualRowBreaks: [5, 9],
          manualColumnBreaks: [2],
          repeatRows: { start: 0, end: 1 },
          repeatColumns: { start: 0, end: 2 },
          headerFooter: {
            header: {
              left: { kind: "text", text: "Quarter & year" },
              center: { kind: "page-number" },
              right: { kind: "date" },
            },
            footer: {
              left: { kind: "workbook-name" },
              center: { kind: "page-count" },
              right: { kind: "sheet-name" },
            },
          },
        },
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const worksheetXml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
    const workbookXml = new TextDecoder().decode(pkg.parts.get("xl/workbook.xml"));
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(worksheetXml.match(/<sheetPr>/g)).toHaveLength(1);
    expect(worksheetXml).toMatch(
      /<sheetPr><tabColor rgb="FF123456"\/><pageSetUpPr fitToPage="1"\/><\/sheetPr>/,
    );
    expect(worksheetXml).toMatch(/<printOptions\b[^>]*headings="1"/);
    expect(worksheetXml).toMatch(/<printOptions\b[^>]*gridLines="1"/);
    expect(worksheetXml).toMatch(/<pageSetup\b[^>]*orientation="landscape"/);
    expect(worksheetXml).toMatch(/<pageSetup\b[^>]*paperWidth="210.5mm"/);
    expect(worksheetXml).toMatch(/<pageSetup\b[^>]*paperHeight="297.5mm"/);
    expect(worksheetXml).toMatch(/<pageSetup\b[^>]*fitToWidth="1"/);
    expect(worksheetXml).toMatch(/<pageSetup\b[^>]*fitToHeight="1"/);
    expect(worksheetXml).toContain('<rowBreaks count="2" manualBreakCount="2">');
    expect(worksheetXml).toContain('<colBreaks count="1" manualBreakCount="1">');
    expect(workbookXml).toContain('name="_xlnm.Print_Area"');
    expect(workbookXml).toContain("'Print &amp; Review'!$A$1:$D$9,'Print &amp; Review'!$F$11:$G$13");
    expect(workbookXml).toContain('name="_xlnm.Print_Titles"');
    expect(decoded.workbook).toEqual({...source, ...emittedDefaults, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true}))});
    expect(decoded.warnings).toEqual([]);
    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{ ...source.sheets[0]!, tabColor: "blue" }],
    })).toThrowError(/invalid tab color/i);
  });

  it("round-trips worksheet policies, editable ranges, and cell protection styles", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}, {
        protection: { locked: false, hiddenFormula: true },
      }],
      sheets: [{
        name: "Protected",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [{
          row: 1,
          col: 1,
          formula: { kind: "ordinary", expression: "1+1" },
          value: { kind: "number", value: 2 },
          styleIndex: 1,
        }],
        merges: [],
        protection: {
          permissions: {
            selectLockedCells: false,
            selectUnlockedCells: true,
            formatCells: true,
            formatColumns: false,
            formatRows: false,
            insertColumns: false,
            insertRows: true,
            insertHyperlinks: false,
            deleteColumns: false,
            deleteRows: true,
            sort: true,
            autoFilter: true,
            pivotTables: false,
            editObjects: false,
            editScenarios: true,
          },
          verifier: { kind: "legacy", hash: "BEEF" },
          editableRanges: [{
            name: "OpenInputs",
            ranges: [
              { start: { row: 1, col: 1 }, end: { row: 4, col: 2 } },
              { start: { row: 6, col: 0 }, end: { row: 6, col: 0 } },
            ],
            access: { kind: "open" },
          }, {
            name: "ManagerOnly",
            ranges: [{ start: { row: 8, col: 3 }, end: { row: 9, col: 4 } }],
            access: {
              kind: "password",
              verifier: {
                kind: "modern",
                algorithm: "SHA-512",
                hashValue: "AQIDBA==",
                saltValue: "BQYHCA==",
                spinCount: 100_000,
              },
            },
          }],
        },
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const worksheetXml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
    const stylesXml = new TextDecoder().decode(pkg.parts.get("xl/styles.xml"));
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(worksheetXml).toMatch(/<sheetProtection\b[^>]*sheet="1"/);
    expect(worksheetXml).toMatch(/<sheetProtection\b[^>]*password="BEEF"/);
    expect(worksheetXml).toMatch(/selectLockedCells="1"/);
    expect(worksheetXml).toMatch(/formatCells="0"/);
    expect(worksheetXml).toContain('name="OpenInputs" sqref="B2:C5 A7"');
    expect(worksheetXml).toMatch(/<protectedRange\b[^>]*name="ManagerOnly"[^>]*sqref="D9:E10"/);
    expect(stylesXml).toMatch(/<xf\b[^>]*applyProtection="1"[^>]*><protection\b[^>]*hidden="1"[^>]*locked="0"\/><\/xf>/);
    expect(decoded.workbook).toEqual({...source, ...emittedDefaults, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true}))});
    expect(decoded.warnings).toEqual([]);
  });

  it("rejects malformed worksheet protection and warns on identity descriptors", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Protected",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        protection: {
          permissions: {
            selectLockedCells: true,
            selectUnlockedCells: true,
            formatCells: false,
            formatColumns: false,
            formatRows: false,
            insertColumns: false,
            insertRows: false,
            insertHyperlinks: false,
            deleteColumns: false,
            deleteRows: false,
            sort: false,
            autoFilter: false,
            pivotTables: false,
            editObjects: false,
            editScenarios: false,
          },
          verifier: { kind: "legacy", hash: "CAFE" },
          editableRanges: [{
            name: "Inputs",
            ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 1 } }],
            access: { kind: "open" },
          }],
        },
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replaceWorksheet = (mutate: (xml: string) => string) => {
      const original = new TextDecoder().decode(base.parts.get("xl/worksheets/sheet1.xml"));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
        ["xl/worksheets/sheet1.xml", new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace(/(<sheetProtection\b[^>]*\/>)/, "$1$1"),
    ))).toThrowError(/duplicate sheetProtection/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('sheet="1"', 'sheet="maybe"'),
    ))).toThrowError(/boolean is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('password="CAFE"', 'algorithmName="SHA-512"'),
    ))).toThrowError(/verifier is incomplete/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('sqref="A1:B3"', 'sqref="B3:A1"'),
    ))).toThrowError(/reference is invalid/i);

    const descriptor = decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('name="Inputs"', 'name="Inputs" securityDescriptor="S-1-5-32"'),
    ));
    expect(descriptor.workbook.sheets[0]?.protection?.editableRanges).toHaveLength(1);
    expect(descriptor.warnings).toContainEqual(expect.objectContaining({
      code: "protection",
      sheetName: "Protected",
    }));

    const schemaDefaults = decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace(/<sheetProtection\b[^>]*\/>/, '<sheetProtection sheet="1"/>'),
    )).workbook.sheets[0]?.protection?.permissions;
    expect(schemaDefaults).toMatchObject({
      selectLockedCells: true,
      selectUnlockedCells: true,
      formatCells: false,
      insertRows: false,
      editObjects: true,
      editScenarios: true,
    });

    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        protection: {
          ...source.sheets[0]!.protection!,
          permissions: {
            ...source.sheets[0]!.protection!.permissions,
            formatCells: "yes" as unknown as boolean,
          },
        },
      }],
    })).toThrowError(/invalid formatCells permission/i);
  });

  it("resolves inherited cell protection and explicit applyProtection=false", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Styles",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [{ row: 0, col: 0, value: { kind: "string", value: "input" } }],
        merges: [],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const styles = new TextDecoder().decode(base.parts.get("xl/styles.xml"))
      .replace(
        /(<cellStyleXfs count="1"><xf\b)([^>]*)(\/>)/,
        '$1$2><protection locked="0" hidden="0"/></xf>',
      )
      .replace(
        /(<cellXfs count="1"><xf\b)([^>]*)(\/>)/,
        '$1 applyProtection="0"$2><protection locked="1" hidden="1"/></xf>',
      );
    const pkg = createOoxmlPackage([
      ...[...base.parts].filter(([name]) => name !== "xl/styles.xml"),
      ["xl/styles.xml", new TextEncoder().encode(styles)],
    ]);

    expect(decodeXlsxCoreWorkbook(pkg).workbook.styles[0]?.protection).toEqual({
      locked: false,
      hiddenFormula: false,
    });
  });

  it("rejects malformed print structures and warns on unsupported print expressions", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Print",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        printSettings: {
          orientation: "portrait",
          paperSize: { kind: "preset", id: "a4" },
          margins: { kind: "preset", id: "normal" },
          scaling: { kind: "percentage", percentage: 85 },
          printGridlines: false,
          printHeadings: false,
          printArea: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }],
          manualRowBreaks: [4],
        },
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replacePart = (partName: string, mutate: (xml: string) => string) => {
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace(/(<pageSetup\b[^>]*\/>)/, "$1$1"),
    ))).toThrowError(/duplicate pageSetup/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace('manualBreakCount="1"', 'manualBreakCount="2"'),
    ))).toThrowError(/manual row-break count/i);
    const unsupportedArea = decodeXlsxCoreWorkbook(replacePart(
      "xl/workbook.xml",
      (xml) => xml.replace("'Print'!$A$1:$B$2", "#REF!"),
    ));
    expect(unsupportedArea.workbook.sheets[0]?.printSettings?.printArea).toBeUndefined();
    expect(unsupportedArea.warnings).toContainEqual(expect.objectContaining({
      code: "print-settings",
      sheetName: "Print",
    }));
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/workbook.xml",
      (xml) => xml.replace(
        "</definedNames>",
        '<definedName name="_xlnm.Print_Area" localSheetId="0">\'Print\'!$C$1:$D$2</definedName></definedNames>',
      ),
    ))).toThrowError(/conflicting duplicate print-area/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        printSettings: {
          ...source.sheets[0]!.printSettings!,
          manualRowBreaks: [0],
        },
      }],
    })).toThrowError(/invalid or duplicate manual row break/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        printSettings: {
          ...source.sheets[0]!.printSettings!,
          printArea: [{ start: { row: 4, col: 0 }, end: { row: 2, col: 1 } }],
        },
      }],
    })).toThrowError(/print area is outside/i);
  });

  it("rejects malformed note authors and relationships while flattening rich text", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Notes",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        notes: [{ row: 0, col: 0, author: "Ada", text: "Plain" }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replacePart = (partName: string, mutate: (xml: string) => string) => {
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/comments1.xml",
      (xml) => xml.replace('authorId="0"', 'authorId="9"'),
    ))).toThrowError(/missing author/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace('r:id="rId2"', 'r:id="rId404"'),
    ))).toThrowError(/invalid legacy drawing relationship/i);

    const rich = decodeXlsxCoreWorkbook(replacePart(
      "xl/comments1.xml",
      (xml) => xml.replace(
        '<t xml:space="preserve">Plain</t>',
        '<r><rPr><b/></rPr><t xml:space="preserve">Plain</t></r>',
      ),
    ));
    expect(rich.workbook.sheets[0]!.notes).toEqual([
      { row: 0, col: 0, author: "Ada", text: "Plain" },
    ]);
    expect(rich.warnings).toContainEqual(expect.objectContaining({
      code: "notes",
      sheetName: "Notes",
    }));

    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        notes: [{ row: 0, col: 0, author: "", text: "Invalid" }],
      }],
    })).toThrowError(/empty author/i);
  });

  it("round-trips conditional-format rules and differential styles", () => {
    const range = { start: { row: 0, col: 0 }, end: { row: 9, col: 1 } };
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      differentialStyles: [{
        numberFormat: "0.00",
        font: {
          bold: true,
          italic: false,
          underline: true,
          color: "#123456",
        },
        fillColor: "#abcdef",
        alignment: { horizontal: "center", vertical: "middle", wrapText: true },
        border: { bottom: { style: "double", color: "#654321" } },
      }],
      sheets: [{
        name: "Rules",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        conditionalFormats: [
          {
            ranges: [range],
            priority: 1,
            stopIfTrue: true,
            differentialStyleIndex: 0,
            condition: {
              type: "cellValue",
              operator: "between",
              value: 1,
              value2: { kind: "formula", expression: "MAX($C$1:$C$3)" },
            },
          },
          {
            ranges: [range],
            priority: 2,
            stopIfTrue: false,
            condition: { type: "formula", expression: "$A1>AVERAGE($A$1:$A$10)" },
          },
          {
            ranges: [range],
            priority: 3,
            stopIfTrue: false,
            condition: { type: "text", operator: "notContains", value: "late" },
          },
          {
            ranges: [range],
            priority: 4,
            stopIfTrue: false,
            condition: { type: "blank", operator: "nonBlank" },
          },
          {
            ranges: [range],
            priority: 5,
            stopIfTrue: false,
            condition: { type: "error", operator: "error" },
          },
          {
            ranges: [range],
            priority: 6,
            stopIfTrue: false,
            condition: { type: "duplicateValues", operator: "unique" },
          },
          {
            ranges: [range],
            priority: 7,
            stopIfTrue: false,
            condition: { type: "rankedValues", direction: "bottom", mode: "percent", value: 20 },
          },
          {
            ranges: [range],
            priority: 8,
            stopIfTrue: false,
            condition: { type: "averageValues", operator: "atOrBelowAverage" },
          },
          {
            ranges: [range],
            priority: 9,
            stopIfTrue: false,
            condition: { type: "relativeDate", operator: "last7Days" },
          },
          {
            ranges: [range],
            priority: 10,
            stopIfTrue: false,
            condition: {
              type: "colorScale",
              minColor: "#f8696b",
              min: { type: "min" },
              midColor: "#ffeb84",
              mid: { type: "percentile", value: 50 },
              maxColor: "#63be7b",
              max: { type: "formula", expression: "MAX($A$1:$A$10)" },
            },
          },
          {
            ranges: [range],
            priority: 11,
            stopIfTrue: false,
            condition: {
              type: "dataBar",
              color: "#5a8ac6",
              negativeColor: "#dc2626",
              axisColor: "#111827",
              min: { type: "number", value: -10 },
              max: { type: "percentile", value: 90 },
              showValue: false,
            },
          },
          {
            ranges: [range],
            priority: 12,
            stopIfTrue: false,
            condition: {
              type: "iconSet",
              iconSet: "3TrafficLights2",
              thresholds: [
                {
                  type: "percent",
                  value: { kind: "formula", expression: "$B$1" },
                  inclusive: true,
                },
                { type: "formula", expression: "PERCENTILE($A$1:$A$10,0.67)", inclusive: false },
              ],
              reverse: true,
              showValue: false,
            },
          },
          {
            ranges: [range],
            priority: 13,
            stopIfTrue: false,
            condition: { type: "text", operator: "equalTo", value: 'Late "again"' },
          },
        ],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const stylesXml = new TextDecoder().decode(pkg.parts.get("xl/styles.xml"));
    const worksheetXml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));

    expect(stylesXml).toContain('<dxfs count="1">');
    expect(stylesXml).toContain('<u val="single"/>');
    expect(stylesXml).not.toContain('<u val="1"/>');
    expect(worksheetXml.match(/<conditionalFormatting\b/g)).toHaveLength(13);
    expect(worksheetXml).toContain('<iconSet iconSet="3TrafficLights2" reverse="1" showValue="0">');
    expect(worksheetXml).toContain('type="percent" val="$B$1"');
    expect(worksheetXml).toContain('gte="0" type="formula" val="PERCENTILE($A$1:$A$10,0.67)"');
    expect(worksheetXml).toContain('uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"');
    expect(worksheetXml).toContain('uri="{78C0D931-6437-407D-A8EE-F0AAD7539E65}"');
    expect(worksheetXml).toContain('<x14:negativeFillColor rgb="FFDC2626"/>');
    expect(worksheetXml).toContain('<x14:axisColor rgb="FF111827"/>');
    expect(decoded.workbook).toEqual({...source, ...emittedDefaults,
      differentialStyles: [{...source.differentialStyles![0], numberFormatId: 2}],
      sheets: source.sheets.map(sheet => ({...sheet, showZeros: true}))});
    expect(decoded.warnings).toEqual([]);
  });

  it("warns and omits unsupported icon-set families", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Rules",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        conditionalFormats: [{
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
          priority: 1,
          stopIfTrue: false,
          condition: {
            type: "iconSet",
            iconSet: "3Arrows",
            thresholds: [
              { type: "percent", value: 33, inclusive: true },
              { type: "percent", value: 67, inclusive: true },
            ],
            reverse: false,
            showValue: true,
          },
        }],
      }],
    };
    const encoded = encodeXlsxCoreWorkbook(source);
    const partName = "xl/worksheets/sheet1.xml";
    const worksheetXml = new TextDecoder().decode(encoded.parts.get(partName));
    const unsupported = worksheetXml.replace('iconSet="3Arrows"', 'iconSet="4Arrows"');
    const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage([
      ...[...encoded.parts].filter(([name]) => name !== partName),
      [partName, new TextEncoder().encode(unsupported)],
    ]));

    expect(decoded.workbook.sheets[0]?.conditionalFormats).toBeUndefined();
    expect(decoded.warnings).toContainEqual(expect.objectContaining({
      code: "conditional-formats",
      sheetName: "Rules",
      message: expect.stringContaining("4Arrows"),
    }));
  });

  it("round-trips data validations while composing worksheet x14 extensions", () => {
    const range = { start: { row: 0, col: 0 }, end: { row: 9, col: 0 } };
    const base = {
      ranges: [range],
      dialect: "standard" as const,
      allowBlank: true,
      showDropDown: false,
      showInputMessage: false,
      showErrorMessage: true,
      errorStyle: "stop" as const,
    };
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Rules",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        conditionalFormats: [{
          ranges: [range],
          priority: 1,
          stopIfTrue: false,
          condition: {
            type: "dataBar",
            color: "#2563eb",
            negativeColor: "#dc2626",
            axisColor: "#111827",
            min: { type: "min" },
            max: { type: "max" },
            showValue: true,
          },
        }],
        dataValidations: [
          {
            ...base,
            type: "list",
            formula1: '"Red,Green,Blue"',
            showInputMessage: true,
            promptTitle: "Choose",
            prompt: "Pick a color",
            errorTitle: "Invalid",
            error: "Choose a listed value",
          },
          {
            ...base,
            type: "whole",
            operator: "between",
            formula1: "1",
            formula2: "10",
          },
          {
            ...base,
            type: "decimal",
            operator: "greaterThan",
            formula1: "AVERAGE($B$1:$B$10)",
            errorStyle: "warning",
          },
          {
            ...base,
            type: "date",
            operator: "greaterThanOrEqual",
            formula1: "45000",
          },
          {
            ...base,
            type: "time",
            operator: "lessThan",
            formula1: "0.5",
          },
          {
            ...base,
            type: "textLength",
            operator: "notBetween",
            formula1: "2",
            formula2: "20",
          },
          {
            ...base,
            type: "custom",
            formula1: "MOD(A1,2)=0",
          },
          {
            ...base,
            dialect: "x14",
            type: "list",
            formula1: "'Lookup'!$A$1:$A$3",
          },
        ],
      }],
    };

    const pkg = encodeXlsxCoreWorkbook(source);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const worksheetXml = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));

    expect(worksheetXml).toContain('<dataValidations count="7">');
    expect(worksheetXml).toContain("<x14:dataValidations");
    expect(worksheetXml).toContain("<xm:sqref");
    expect(worksheetXml.match(/<extLst>/g)).toHaveLength(2);
    expect(worksheetXml.match(/uri="\{78C0D931-6437-407D-A8EE-F0AAD7539E65\}"/g))
      .toHaveLength(1);
    expect(worksheetXml.match(/uri="\{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF\}"/g))
      .toHaveLength(1);
    expect(decoded.workbook).toEqual({...source, ...emittedDefaults, sheets: source.sheets.map(sheet => ({...sheet, showZeros: true}))});
    expect(decoded.warnings).toEqual([]);
  });

  it("rejects malformed standard and x14 data-validation records", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Rules",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        dataValidations: [{
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          dialect: "standard",
          type: "whole",
          operator: "between",
          formula1: "1",
          formula2: "10",
          allowBlank: true,
          showDropDown: false,
          showInputMessage: false,
          showErrorMessage: true,
          errorStyle: "stop",
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replaceWorksheet = (mutate: (xml: string) => string) => {
      const partName = "xl/worksheets/sheet1.xml";
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('<dataValidations count="1">', '<dataValidations count="2">'),
    ))).toThrowError(/count does not match/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('sqref="A1"', 'sqref="A0"'),
    ))).toThrowError(/range is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace("<formula2>10</formula2>", ""),
    ))).toThrowError(/missing formula2/i);
    const unusedFormula2 = decodeXlsxCoreWorkbook(replaceWorksheet(
      (xml) => xml.replace('operator="between"', 'operator="greaterThan"'),
    ));
    expect(unusedFormula2.workbook.sheets[0]?.dataValidations?.[0]?.formula2)
      .toBeUndefined();
    expect(unusedFormula2.warnings).toContainEqual(expect.objectContaining({
      code: "data-validation",
      sheetName: "Rules",
    }));

    const x14Base = encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        dataValidations: [{
          ...source.sheets[0]!.dataValidations![0]!,
          dialect: "x14",
        }],
      }],
    });
    const replaceX14Worksheet = (mutate: (xml: string) => string) => {
      const partName = "xl/worksheets/sheet1.xml";
      const original = new TextDecoder().decode(x14Base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...x14Base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };
    expect(() => decodeXlsxCoreWorkbook(replaceX14Worksheet(
      (xml) => xml.replace(
        /(<xm:sqref\b[^>]*>)A1(<\/xm:sqref>)/,
        "$1A0$2",
      ),
    ))).toThrowError(/range is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replaceX14Worksheet(
      (xml) => xml.replace(
        /(<x14:dataValidations\b[^>]*\bcount=")1(")/,
        (_match, before: string, after: string) => `${before}2${after}`,
      ),
    ))).toThrowError(/count does not match/i);
    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        dataValidations: [{
          ...source.sheets[0]!.dataValidations![0]!,
          formula2: undefined,
        }],
      }],
    })).toThrowError(/missing formula2/i);
  });

  it("rejects malformed conditional formats and reports unsupported rule extensions", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      differentialStyles: [{ fillColor: "#fee2e2" }],
      sheets: [{
        name: "Rules",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        conditionalFormats: [{
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
          priority: 1,
          stopIfTrue: false,
          differentialStyleIndex: 0,
          condition: { type: "cellValue", operator: "greaterThan", value: 1 },
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replacePart = (partName: string, mutate: (xml: string) => string) => {
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace(' priority="1"', ""),
    ))).toThrowError(/missing its priority/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace('dxfId="0"', 'dxfId="9"'),
    ))).toThrowError(/missing differential style/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace('sqref="A1"', 'sqref="A0"'),
    ))).toThrowError(/range is invalid/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/styles.xml",
      (xml) => xml.replace('<dxfs count="1">', '<dxfs count="2">'),
    ))).toThrowError(/differential-style count/i);

    const iconSet = decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace('type="cellIs"', 'type="iconSet"'),
    ));
    expect(iconSet.workbook.sheets[0]?.conditionalFormats).toBeUndefined();
    expect(iconSet.warnings).toContainEqual(expect.objectContaining({
      code: "conditional-formats",
      sheetName: "Rules",
    }));

    expect(() => encodeXlsxCoreWorkbook({
      ...source,
      sheets: [{
        ...source.sheets[0]!,
        conditionalFormats: [{
          ...source.sheets[0]!.conditionalFormats![0]!,
          ranges: [],
        }],
      }],
    })).toThrowError(/has no ranges/i);
  });

  it("rejects malformed table parts and imports active table predicates", () => {
    const source: XlsxCoreWorkbookRecord = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Sheet1",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        columns: [],
        rows: [],
        cells: [],
        merges: [],
        tables: [{
          id: 1,
          name: "DataTable",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
          hasHeaders: true,
          showTotals: false,
          showFilterButtons: true,
          columns: [{ id: 1, name: "Name" }, { id: 2, name: "Value" }],
          style: {
            name: "TableStyleMedium2",
            firstColumn: false,
            lastColumn: false,
            bandedRows: true,
            bandedColumns: false,
          },
        }],
      }],
    };
    const base = encodeXlsxCoreWorkbook(source);
    const replacePart = (partName: string, mutate: (xml: string) => string) => {
      const original = new TextDecoder().decode(base.parts.get(partName));
      const changed = mutate(original);
      expect(changed).not.toBe(original);
      return createOoxmlPackage([
        ...[...base.parts].filter(([name]) => name !== partName),
        [partName, new TextEncoder().encode(changed)],
      ]);
    };

    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/tables/table1.xml",
      (xml) => xml.replace('<tableColumns count="2">', '<tableColumns count="3">'),
    ))).toThrowError(/mismatched tableColumns count/i);
    expect(() => decodeXlsxCoreWorkbook(replacePart(
      "xl/worksheets/sheet1.xml",
      (xml) => xml.replace('<tableParts count="1">', '<tableParts count="2">'),
    ))).toThrowError(/tableParts count/i);

    const activeFilter = decodeXlsxCoreWorkbook(replacePart(
      "xl/tables/table1.xml",
      (xml) => xml.replace(
        /<autoFilter([^>]*)\/>/,
        '<autoFilter$1><filterColumn colId="1"><filters><filter val="Tea"/></filters></filterColumn></autoFilter>',
      ),
    ));
    expect(activeFilter.workbook.sheets[0]?.tables?.[0]?.autoFilter?.columns)
      .toEqual([{
        col: 1,
        criterion: { kind: "values", values: ["Tea"], includeBlank: false },
      }]);
    expect(activeFilter.warnings).toEqual([]);
  });

});
