import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {serializeRuntimeXlsxWorkbook} from "../../runtime";

export async function createInteropChartWorkbook() {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  const chartSheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {
    const result = await runtime.execute(command);
    if (result.status !== "committed") throw Error(JSON.stringify(result));
  }
  try {
    await commit({kind: "sheet.rename", sheetId: chartSheetId, name: "Chart Data"});
  for (const [row, col, input] of [
    [0, 0, "Month"],
    [0, 1, "Revenue"],
    [0, 2, "Cost"],
    [1, 0, "1"],
    [1, 1, "10"],
    [1, 2, "4"],
    [2, 0, "2"],
    [2, 1, "15"],
    [2, 2, "6"],
    [3, 0, "3"],
    [3, 1, "12"],
    [3, 2, "5"],
  ] as const) await commit({kind: "cells.write", sheetId: chartSheetId, writes: [{row, col, input}]});
  for (const [index, type] of (["column", "bar", "line", "area", "pie", "doughnut", "scatter", "bubble"] as const).entries()) {
      await commit({kind: "chart.create", definition: {
        sheetId: chartSheetId, zIndex: index + 1,
        name: `${type} chart`,
        anchor: {
          cell: { row: index * 13, col: 4 },
          offsetX: 6,
          offsetY: 8,
          width: 420,
          height: 240,
        },
        chart: {
          type,
          title: `${type} title`,
          showTitle: true,
          source: {
            kind: "range",
            sheetId: chartSheetId,
            range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
            orientation: "columns",
          },
          legend: { position: "bottom" },
          ...(type === "column"
            ? {
                series: [
                  { sourceLine: {sheetId: chartSheetId, range: {start: {row: 1, col: 1}, end: {row: 3, col: 1}}} },
                  {
                    axisGroup: "secondary" as const,
                    chartType: "line" as const,
                    sourceLine: {sheetId: chartSheetId, range: {start: {row: 1, col: 2}, end: {row: 3, col: 2}}},
                    style: {
                      line: { color: "#7c3aed", dash: "dash" as const, width: 2 },
                      marker: { shape: "circle" as const, size: 8 },
                    },
                  },
                ],
                axes: {
                  primaryValue: { maximum: 20, minimum: 0 },
                  secondaryCategory: { labelRotation: -30, reverse: true },
                  secondaryValue: {
                    majorUnit: 2,
                    maximum: 10,
                    minimum: 0,
                    numberFormat: "0.0",
                    title: { text: "Secondary values" },
                  },
                },
              }
            : {}),
          ...(type === "bar"
            ? {
                series: [
                  { sourceLine: {sheetId: chartSheetId, range: {start: {row: 1, col: 1}, end: {row: 3, col: 1}}} },
                  {
                    axisGroup: "secondary" as const,
                    chartType: "line" as const,
                    sourceLine: {sheetId: chartSheetId, range: {start: {row: 1, col: 2}, end: {row: 3, col: 2}}},
                  },
                ],
                axes: {
                  secondaryCategory: { position: "right" as const, reverse: true },
                  secondaryValue: { maximum: 10, minimum: 0, position: "top" as const },
                },
              }
            : {}),
          ...(type === "area"
            ? {
                series: [
                  { sourceLine: {sheetId: chartSheetId, range: {start: {row: 1, col: 1}, end: {row: 3, col: 1}}} },
                  {
                    axisGroup: "secondary" as const,
                    chartType: "scatter" as const,
                    sourceLine: {sheetId: chartSheetId, range: {start: {row: 1, col: 2}, end: {row: 3, col: 2}}},
                  },
                ],
                axes: {
                  secondaryCategory: { maximum: 4, minimum: 0 },
                  secondaryValue: { maximum: 10, minimum: 0 },
                },
              }
            : {}),
          ...(type === "scatter"
            ? {
                series: [
                  { sourceLine: {sheetId: chartSheetId, range: {start: {row: 1, col: 1}, end: {row: 3, col: 1}}} },
                  { axisGroup: "secondary" as const, sourceLine: {sheetId: chartSheetId, range: {start: {row: 1, col: 2}, end: {row: 3, col: 2}}} },
                ],
                axes: {
                  primaryCategory: { maximum: 4, minimum: 0 },
                  primaryValue: { maximum: 20, minimum: 0 },
                  secondaryCategory: { maximum: 4, minimum: 0 },
                  secondaryValue: { maximum: 10, minimum: 0 },
                },
              }
            : {}),
          ...(type === "bubble"
            ? {
                series: [{
                  sourceIndex: 0,
                  xValuesSource: {
                    sheetId: chartSheetId,
                    range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
                  },
                  bubbleSizeSource: {
                    sheetId: chartSheetId,
                    range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
                  },
                }],
              }
            : {}),
          ...(type === "line"
            ? {
                titleOptions: {
                  position: "overlay" as const,
                  style: {
                    bold: true,
                    color: "#1e3a8a",
                    fontFamily: "Aptos Display",
                    fontSize: 16,
                  },
                },
                legend: {
                  position: "top" as const,
                  style: { color: "#334155", fontFamily: "Aptos", fontSize: 10 },
                },
                dataLabels: true,
                dataLabelOptions: {
                  numberFormat: "0.0",
                  position: "center" as const,
                  separator: " | ",
                  showValue: true,
                  style: { bold: true, color: "#111827", fontSize: 9 },
                },
                axes: {
                  primaryCategory: {
                    axisType: "date" as const,
                    labelRotation: -30,
                    majorUnit: 1,
                    position: "top" as const,
                    reverse: true,
                    title: { text: "Period", style: { bold: true, color: "#475569" } },
                  },
                  primaryValue: {
                    logarithmic: true,
                    logBase: 10,
                    majorGridlines: {
                      line: { color: "#94a3b8", dash: "dot" as const, width: 0.75 },
                    },
                    maximum: 100,
                    minimum: 1,
                    numberFormat: "$0.00",
                    position: "right" as const,
                    title: { text: "Amount", style: { italic: true, color: "#0f172a" } },
                  },
                },
                seriesStyles: [{
                  line: { color: "#2563eb", dash: "dashDot" as const, width: 2.5 },
                  marker: {
                    shape: "diamond" as const,
                    size: 11,
                    fill: { color: "#f59e0b" },
                    line: { color: "#78350f", width: 1.5 },
                  },
                }],
                categoryStyles: [{ fill: { color: "#ef4444" }, sourceLine: {sheetId: chartSheetId, range: {start: {row: 1, col: 0}, end: {row: 1, col: 2}}} }],
                style: {
                  chartArea: {
                    fill: { color: "#ffffff" },
                    line: { color: "#64748b", width: 1 },
                  },
                  plotArea: {
                    fill: { color: "#f8fafc" },
                    line: { color: "#cbd5e1", dash: "dot" as const, width: 0.5 },
                  },
                },
              }
            : {}),
        },
      }});
    }
    const before = runtime.snapshot(), document = before.document();
    const exported = await serializeRuntimeXlsxWorkbook(document);
    if (runtime.snapshot() !== before || JSON.stringify(runtime.snapshot().document()) !== JSON.stringify(document)) throw Error("Export mutated its source");
    return exported;
  } finally {runtime.dispose();}
}
