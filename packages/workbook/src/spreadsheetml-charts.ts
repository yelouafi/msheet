import { colToLetter, labelToCoord } from "@msheet/core/cell-address";
import {
  tokenizeXml,
  writeXml,
  type XmlElementNode,
  type XmlStartElementToken,
  type XmlWriteAttribute,
  type XmlWriteNode,
} from "@msheet/ooxml";
import type {
  XlsxCoreChartCellReferenceRecord,
  XlsxCoreChartRangeReferenceRecord,
  XlsxCoreChartRecord,
  XlsxCoreChartSeriesRecord,
  XlsxCoreChartType,
  XlsxCoreMergeRecord,
} from "./xlsx-core-records";
import { CHART_NAMESPACE, DRAWING_NAMESPACE } from "./spreadsheetml-drawings";
import {
  XlsxWorkbookFormatError,
  type XlsxCompatibilityWarningCode,
} from "./xlsx-workbook";

const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;
const MAX_CHART_SERIES = 1_000;
const CHART_TYPES = new Set<XlsxCoreChartType>([
  "column",
  "bar",
  "line",
  "area",
  "pie",
  "doughnut",
  "scatter",
]);

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

interface MutableSeries {
  name?: string;
  nameSource?: XlsxCoreChartCellReferenceRecord;
  categorySource?: XlsxCoreChartRangeReferenceRecord;
  valuesSource?: XlsxCoreChartRangeReferenceRecord;
  xValuesSource?: XlsxCoreChartRangeReferenceRecord;
}

interface FormulaCapture {
  kind: "title" | "name" | "category" | "values" | "xValues";
  text: string;
}

interface TextCapture {
  text: string;
  target: "title" | "seriesName";
}

interface MutableDataLabels {
  position?: "bestFit" | "center" | "insideBase" | "insideEnd" | "outsideEnd";
  showCategoryName?: boolean;
  showLegendKey?: boolean;
  showPercentage?: boolean;
  showSeriesName?: boolean;
  showValue?: boolean;
}

export interface SpreadsheetMlChartWarningSink {
  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void;
}

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function plainAttribute(token: XmlStartElementToken, localName: string): string | undefined {
  return token.attributes.find((candidate) => (
    candidate.name.localName === localName && candidate.name.namespaceUri === null
  ))?.value;
}

function parseBoolean(value: string | undefined, fallback: boolean): boolean {
  if (value === undefined) return fallback;
  if (value === "1" || value === "true") return true;
  if (value === "0" || value === "false") return false;
  return invalidFile(`A chart boolean is invalid: ${JSON.stringify(value)}.`);
}

function isFrame(frame: ElementFrame | undefined, localName: string, namespaceUri = CHART_NAMESPACE): boolean {
  return frame?.localName === localName && frame.namespaceUri === namespaceUri;
}

function hasAncestor(stack: readonly ElementFrame[], localName: string, namespaceUri = CHART_NAMESPACE): boolean {
  return stack.some((frame) => isFrame(frame, localName, namespaceUri));
}

function parseCellRange(text: string): XlsxCoreMergeRecord {
  const [startText, endText = startText, extra] = text.split(":");
  if (extra !== undefined || !startText || !endText) invalidFile("A chart formula has an invalid range.");
  const start = labelToCoord(startText.replace(/\$/g, ""));
  const end = labelToCoord(endText.replace(/\$/g, ""));
  if (
    !start
    || !end
    || start.row < 0
    || start.col < 0
    || end.row < start.row
    || end.col < start.col
    || end.row >= MAX_XLSX_ROWS
    || end.col >= MAX_XLSX_COLUMNS
  ) invalidFile("A chart formula references an invalid worksheet range.");
  return { start, end };
}

function parseChartReference(
  value: string,
  sheetNames: readonly string[],
): XlsxCoreChartRangeReferenceRecord | undefined {
  const formula = value.trim().replace(/^=/, "");
  const match = formula.match(/^(?:'((?:[^']|'')+)'|([^'!]+))!(\$?[A-Z]{1,3}\$?[1-9]\d*(?::\$?[A-Z]{1,3}\$?[1-9]\d*)?)$/i);
  if (!match) return undefined;
  const sheetName = (match[1] ? match[1].replace(/''/g, "'") : match[2])!;
  const normalized = sheetName.normalize("NFC").toLocaleLowerCase();
  const sheetIndex = sheetNames.findIndex((candidate) => (
    candidate.normalize("NFC").toLocaleLowerCase() === normalized
  ));
  if (sheetIndex < 0) invalidFile(`A chart formula targets a missing worksheet: ${JSON.stringify(sheetName)}.`);
  return { sheetIndex, range: parseCellRange(match[3]!) };
}

function asCellReference(
  reference: XlsxCoreChartRangeReferenceRecord,
): XlsxCoreChartCellReferenceRecord {
  if (
    reference.range.start.row !== reference.range.end.row
    || reference.range.start.col !== reference.range.end.col
  ) invalidFile("A chart text formula must reference one cell.");
  return {
    sheetIndex: reference.sheetIndex,
    row: reference.range.start.row,
    col: reference.range.start.col,
  };
}

function rangeEquals(
  left: XlsxCoreChartRangeReferenceRecord | undefined,
  right: XlsxCoreChartRangeReferenceRecord | undefined,
): boolean {
  return left?.sheetIndex === right?.sheetIndex
    && left?.range.start.row === right?.range.start.row
    && left?.range.start.col === right?.range.start.col
    && left?.range.end.row === right?.range.end.row
    && left?.range.end.col === right?.range.end.col;
}

function deriveChartSource(
  series: readonly XlsxCoreChartSeriesRecord[],
): XlsxCoreChartRecord["source"] | undefined {
  const references = series.flatMap((item) => [
    item.valuesSource,
    ...(item.categorySource ? [item.categorySource] : []),
    ...(item.xValuesSource ? [item.xValuesSource] : []),
    ...(item.nameSource ? [{
      sheetIndex: item.nameSource.sheetIndex,
      range: {
        start: { row: item.nameSource.row, col: item.nameSource.col },
        end: { row: item.nameSource.row, col: item.nameSource.col },
      },
    }] : []),
  ]);
  const sheetIndex = references[0]?.sheetIndex;
  if (sheetIndex === undefined || references.some((reference) => reference.sheetIndex !== sheetIndex)) {
    return undefined;
  }
  let minRow = Number.POSITIVE_INFINITY;
  let minCol = Number.POSITIVE_INFINITY;
  let maxRow = -1;
  let maxCol = -1;
  for (const reference of references) {
    minRow = Math.min(minRow, reference.range.start.row);
    minCol = Math.min(minCol, reference.range.start.col);
    maxRow = Math.max(maxRow, reference.range.end.row);
    maxCol = Math.max(maxCol, reference.range.end.col);
  }
  if (maxRow < 0 || maxCol < 0) return undefined;
  const firstValues = series[0]?.valuesSource.range;
  const orientation = firstValues
    && firstValues.start.row === firstValues.end.row
    && firstValues.start.col !== firstValues.end.col
    ? "rows"
    : "columns";
  return {
    sheetIndex,
    range: { start: { row: minRow, col: minCol }, end: { row: maxRow, col: maxCol } },
    orientation,
  };
}

function chartTypeFromGroup(localName: string, barDirection: string | undefined): XlsxCoreChartType | undefined {
  if (localName === "barChart") return barDirection === "bar" ? "bar" : "column";
  if (localName === "lineChart") return "line";
  if (localName === "areaChart") return "area";
  if (localName === "pieChart") return "pie";
  if (localName === "doughnutChart") return "doughnut";
  if (localName === "scatterChart") return "scatter";
  return undefined;
}

export function parseSpreadsheetMlChart(
  bytes: Uint8Array,
  sheetNames: readonly string[],
  name: string,
  anchor: XlsxCoreChartRecord["anchor"],
  zIndex: number,
  warnings: SpreadsheetMlChartWarningSink,
  hostSheetName: string,
): XlsxCoreChartRecord | undefined {
  const stack: ElementFrame[] = [];
  const series: XlsxCoreChartSeriesRecord[] = [];
  let rootSeen = false;
  let chartSeen = false;
  let currentSeries: MutableSeries | null = null;
  let formulaCapture: FormulaCapture | null = null;
  let textCapture: TextCapture | null = null;
  let title = "";
  let titleSource: XlsxCoreChartCellReferenceRecord | undefined;
  let titleSeen = false;
  let autoTitleDeleted = false;
  let groupLocalName: string | undefined;
  let barDirection: string | undefined;
  let groupCount = 0;
  let showLegend = false;
  let legendPosition: XlsxCoreChartRecord["legendPosition"];
  let legendOverlay: boolean | undefined;
  let categoryAxisSeen = false;
  let valueAxisCount = 0;
  let categoryAxisDeleted = false;
  const valueAxisDeleted: boolean[] = [];
  let showGridlines = false;
  let blankCellMode: XlsxCoreChartRecord["blankCellMode"];
  let includeHiddenRows: boolean | undefined;
  const dataLabels: MutableDataLabels = {};
  let dataLabelsSeen = false;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (formulaCapture) formulaCapture.text += token.value;
      if (textCapture) textCapture.text += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (formulaCapture && isFrame(ended, "f")) {
        const reference = parseChartReference(formulaCapture.text, sheetNames);
        if (!reference) {
          warnings.add(
            "charts",
            "A chart with an unsupported source formula was not imported.",
            hostSheetName,
          );
          return undefined;
        }
        if (formulaCapture.kind === "title") titleSource = asCellReference(reference);
        else if (!currentSeries) invalidFile("A chart series formula is outside a series.");
        else if (formulaCapture.kind === "name") currentSeries.nameSource = asCellReference(reference);
        else if (formulaCapture.kind === "category") currentSeries.categorySource = reference;
        else if (formulaCapture.kind === "xValues") currentSeries.xValuesSource = reference;
        else currentSeries.valuesSource = reference;
        formulaCapture = null;
      }
      if (
        textCapture
        && (
          isFrame(ended, "t", DRAWING_NAMESPACE)
          || (textCapture.target === "seriesName" && isFrame(ended, "v"))
        )
      ) {
        const value = textCapture.text;
        if (textCapture.target === "title") title += value;
        else if (currentSeries) currentSeries.name = `${currentSeries.name ?? ""}${value}`;
        textCapture = null;
      }
      if (currentSeries && isFrame(ended, "ser")) {
        if (!currentSeries.valuesSource) invalidFile("A chart series is missing its values formula.");
        series.push({
          ...(currentSeries.name?.trim() ? { name: currentSeries.name.trim() } : {}),
          ...(currentSeries.nameSource ? { nameSource: currentSeries.nameSource } : {}),
          ...(currentSeries.categorySource ? { categorySource: currentSeries.categorySource } : {}),
          valuesSource: currentSeries.valuesSource,
          ...(currentSeries.xValuesSource ? { xValuesSource: currentSeries.xValuesSource } : {}),
        });
        if (series.length > MAX_CHART_SERIES) {
          throw new XlsxWorkbookFormatError("file-too-large", "A chart contains too many series.");
        }
        currentSeries = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (rootSeen || token.name.localName !== "chartSpace" || token.name.namespaceUri !== CHART_NAMESPACE) {
        invalidFile("A chart part has an invalid root element.");
      }
      rootSeen = true;
    } else if (token.name.namespaceUri === CHART_NAMESPACE) {
      const localName = token.name.localName;
      if (localName === "chart" && isFrame(parent, "chartSpace")) chartSeen = true;
      if (localName === "title" && isFrame(parent, "chart")) titleSeen = true;
      if (localName === "autoTitleDeleted" && isFrame(parent, "chart")) {
        autoTitleDeleted = parseBoolean(plainAttribute(token, "val"), true);
      }
      if (
        isFrame(parent, "plotArea")
        && (
          localName === "barChart"
          || localName === "lineChart"
          || localName === "areaChart"
          || localName === "pieChart"
          || localName === "doughnutChart"
          || localName === "scatterChart"
        )
      ) {
        groupCount += 1;
        groupLocalName = localName;
      } else if (isFrame(parent, "plotArea") && /Chart$/.test(localName)) {
        warnings.add("charts", "An unsupported chart family was not imported.", hostSheetName);
        return undefined;
      }
      if (localName === "barDir" && hasAncestor(stack, "barChart")) {
        barDirection = plainAttribute(token, "val");
      }
      if (localName === "ser" && groupLocalName && hasAncestor(stack, groupLocalName)) {
        if (currentSeries) invalidFile("Chart series cannot be nested.");
        currentSeries = {};
      }
      if (localName === "f") {
        const kind = hasAncestor(stack, "title") ? "title"
          : hasAncestor(stack, "xVal") ? "xValues"
            : hasAncestor(stack, "yVal") || hasAncestor(stack, "val") ? "values"
              : hasAncestor(stack, "cat") ? "category"
                : hasAncestor(stack, "tx") && currentSeries ? "name" : undefined;
        if (kind) formulaCapture = { kind, text: "" };
      }
      if (localName === "legend" && isFrame(parent, "chart")) showLegend = true;
      if (localName === "legendPos" && hasAncestor(stack, "legend")) {
        const position = plainAttribute(token, "val");
        legendPosition = position === "b" ? "bottom"
          : position === "l" ? "left"
            : position === "r" ? "right"
              : position === "t" ? "top"
                : position === "tr" ? "topRight" : undefined;
      }
      if (localName === "overlay" && hasAncestor(stack, "legend")) {
        legendOverlay = parseBoolean(plainAttribute(token, "val"), false);
      }
      if (localName === "catAx" && isFrame(parent, "plotArea")) categoryAxisSeen = true;
      if (localName === "valAx" && isFrame(parent, "plotArea")) {
        valueAxisCount += 1;
        valueAxisDeleted.push(false);
      }
      if (localName === "delete" && hasAncestor(stack, "catAx")) {
        categoryAxisDeleted ||= parseBoolean(plainAttribute(token, "val"), false);
      }
      if (localName === "delete" && hasAncestor(stack, "valAx")) {
        valueAxisDeleted[valueAxisDeleted.length - 1] = parseBoolean(
          plainAttribute(token, "val"),
          false,
        );
      }
      if (localName === "majorGridlines" && hasAncestor(stack, "valAx")) showGridlines = true;
      if (localName === "plotVisOnly" && isFrame(parent, "chart")) {
        includeHiddenRows = !parseBoolean(plainAttribute(token, "val"), true);
      }
      if (localName === "dispBlanksAs" && isFrame(parent, "chart")) {
        const value = plainAttribute(token, "val");
        blankCellMode = value === "zero" ? "zero" : value === "span" ? "connect" : "gap";
      }
      if (localName === "dLbls" && groupLocalName && hasAncestor(stack, groupLocalName)) {
        dataLabelsSeen = true;
      }
      if (hasAncestor(stack, "dLbls")) {
        const value = plainAttribute(token, "val");
        if (localName === "showLegendKey") dataLabels.showLegendKey = parseBoolean(value, false);
        if (localName === "showVal") dataLabels.showValue = parseBoolean(value, false);
        if (localName === "showCatName") dataLabels.showCategoryName = parseBoolean(value, false);
        if (localName === "showSerName") dataLabels.showSeriesName = parseBoolean(value, false);
        if (localName === "showPercent") dataLabels.showPercentage = parseBoolean(value, false);
        if (localName === "dLblPos") {
          const position = value;
          dataLabels.position = position === "bestFit" || position === "ctr"
            || position === "inBase" || position === "inEnd" || position === "outEnd"
            ? position === "ctr" ? "center"
              : position === "inBase" ? "insideBase"
                : position === "inEnd" ? "insideEnd"
                  : position === "outEnd" ? "outsideEnd" : "bestFit"
            : undefined;
        }
      }
      if (localName === "spPr" || localName === "txPr") {
        warnings.add("charts", "Some chart styling was normalized during import.", hostSheetName);
      }
      if (localName === "extLst") {
        warnings.add("charts", "Extended chart metadata was not retained.", hostSheetName);
      }
    }
    if (
      token.name.namespaceUri === DRAWING_NAMESPACE
      && token.name.localName === "t"
      && hasAncestor(stack, "title")
    ) textCapture = { text: "", target: "title" };
    if (
      token.name.namespaceUri === DRAWING_NAMESPACE
      && token.name.localName === "t"
      && currentSeries
      && hasAncestor(stack, "tx")
    ) textCapture = { text: "", target: "seriesName" };
    if (
      token.name.namespaceUri === CHART_NAMESPACE
      && token.name.localName === "v"
      && currentSeries
      && isFrame(parent, "tx")
    ) textCapture = { text: "", target: "seriesName" };
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen || !chartSeen) invalidFile("A chart part is incomplete.");
  if (groupCount !== 1 || !groupLocalName) {
    warnings.add("charts", "Combo charts are not imported by this chart slice yet.", hostSheetName);
    return undefined;
  }
  const type = chartTypeFromGroup(groupLocalName, barDirection);
  if (!type || !CHART_TYPES.has(type) || series.length === 0) {
    warnings.add("charts", "An unsupported or empty chart was not imported.", hostSheetName);
    return undefined;
  }
  const sharedCategory = series[0]?.categorySource;
  if (type !== "scatter" && series.some((item) => !rangeEquals(item.categorySource, sharedCategory))) {
    warnings.add("charts", "A chart with per-series category ranges was not imported.", hostSheetName);
    return undefined;
  }
  const source = deriveChartSource(series);
  if (!source) {
    warnings.add(
      "charts",
      "A chart whose series span multiple worksheets was not imported by this chart slice.",
      hostSheetName,
    );
    return undefined;
  }
  return {
    name,
    zIndex,
    anchor,
    type,
    source,
    series,
    ...(title.trim() ? { title: title.trim() } : {}),
    ...(titleSource ? { titleSource } : {}),
    showTitle: titleSeen && !autoTitleDeleted,
    showLegend,
    ...(legendPosition ? { legendPosition } : {}),
    ...(legendOverlay !== undefined ? { legendOverlay } : {}),
    showCategoryAxis: type === "scatter"
      ? valueAxisCount > 0 && !valueAxisDeleted[0]
      : categoryAxisSeen && !categoryAxisDeleted,
    showValueAxis: type === "scatter"
      ? valueAxisCount > 1 && !valueAxisDeleted[1]
      : valueAxisCount > 0 && !valueAxisDeleted[0],
    showGridlines,
    ...(dataLabelsSeen ? { dataLabels } : {}),
    ...(blankCellMode ? { blankCellMode } : {}),
    ...(includeHiddenRows !== undefined ? { includeHiddenRows } : {}),
  };
}

function node(
  prefix: string,
  namespaceUri: string,
  localName: string,
  attributes: readonly XmlWriteAttribute[] = [],
  children: readonly XmlWriteNode[] = [],
): XmlElementNode {
  return {
    type: "element",
    name: { prefix, localName, namespaceUri },
    ...(attributes.length > 0 ? { attributes } : {}),
    ...(children.length > 0 ? { children } : {}),
  };
}

function c(localName: string, attributes: readonly XmlWriteAttribute[] = [], children: readonly XmlWriteNode[] = []): XmlElementNode {
  return node("c", CHART_NAMESPACE, localName, attributes, children);
}

function a(localName: string, attributes: readonly XmlWriteAttribute[] = [], children: readonly XmlWriteNode[] = []): XmlElementNode {
  return node("a", DRAWING_NAMESPACE, localName, attributes, children);
}

function attr(localName: string, value: string): XmlWriteAttribute {
  return { name: { localName }, value };
}

function valueNode(localName: string, value: string | number | boolean): XmlElementNode {
  return c(localName, [attr("val", typeof value === "boolean" ? (value ? "1" : "0") : String(value))]);
}

function quoteSheetName(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

function absoluteCell(row: number, col: number): string {
  if (
    !Number.isInteger(row)
    || !Number.isInteger(col)
    || row < 0
    || col < 0
    || row >= MAX_XLSX_ROWS
    || col >= MAX_XLSX_COLUMNS
  ) invalidFile("A chart reference is outside the worksheet grid.");
  return `$${colToLetter(col)}$${row + 1}`;
}

function referenceFormula(
  reference: XlsxCoreChartRangeReferenceRecord,
  sheetNames: readonly string[],
): string {
  const sheetName = sheetNames[reference.sheetIndex];
  if (!sheetName) invalidFile("A chart references a missing worksheet.");
  const start = absoluteCell(reference.range.start.row, reference.range.start.col);
  const end = absoluteCell(reference.range.end.row, reference.range.end.col);
  return `${quoteSheetName(sheetName)}!${start === end ? start : `${start}:${end}`}`;
}

function cellFormula(
  reference: XlsxCoreChartCellReferenceRecord,
  sheetNames: readonly string[],
): string {
  return referenceFormula({
    sheetIndex: reference.sheetIndex,
    range: {
      start: { row: reference.row, col: reference.col },
      end: { row: reference.row, col: reference.col },
    },
  }, sheetNames);
}

function formulaReference(kind: "strRef" | "numRef", formula: string): XmlElementNode {
  return c(kind, [], [c("f", [], [{ type: "text", value: formula }])]);
}

function writeSeries(
  series: XlsxCoreChartSeriesRecord,
  index: number,
  type: XlsxCoreChartType,
  sheetNames: readonly string[],
): XmlElementNode {
  const children: XmlWriteNode[] = [valueNode("idx", index), valueNode("order", index)];
  if (series.nameSource) {
    children.push(c("tx", [], [formulaReference("strRef", cellFormula(series.nameSource, sheetNames))]));
  } else if (series.name) {
    children.push(c("tx", [], [c("v", [], [{ type: "text", value: series.name }])]));
  }
  if (type === "line" || type === "scatter") {
    children.push(c("marker", [], [valueNode("symbol", "auto")]));
  }
  if (type === "scatter") {
    if (!series.xValuesSource) invalidFile("A scatter chart series is missing its x-values formula.");
    children.push(
      c("xVal", [], [formulaReference("numRef", referenceFormula(series.xValuesSource, sheetNames))]),
      c("yVal", [], [formulaReference("numRef", referenceFormula(series.valuesSource, sheetNames))]),
    );
  } else {
    if (series.categorySource) {
      children.push(c("cat", [], [formulaReference("strRef", referenceFormula(series.categorySource, sheetNames))]));
    }
    children.push(c("val", [], [formulaReference("numRef", referenceFormula(series.valuesSource, sheetNames))]));
  }
  if (type === "line" || type === "scatter") children.push(valueNode("smooth", false));
  const localName = type === "pie" || type === "doughnut" ? "ser" : "ser";
  return c(localName, [], children);
}

function writeDataLabels(dataLabels: NonNullable<XlsxCoreChartRecord["dataLabels"]>): XmlElementNode {
  const position = dataLabels.position === "center" ? "ctr"
    : dataLabels.position === "insideBase" ? "inBase"
      : dataLabels.position === "insideEnd" ? "inEnd"
        : dataLabels.position === "outsideEnd" ? "outEnd"
          : dataLabels.position;
  return c("dLbls", [], [
    ...(position ? [valueNode("dLblPos", position)] : []),
    valueNode("showLegendKey", dataLabels.showLegendKey ?? false),
    valueNode("showVal", dataLabels.showValue ?? false),
    valueNode("showCatName", dataLabels.showCategoryName ?? false),
    valueNode("showSerName", dataLabels.showSeriesName ?? false),
    valueNode("showPercent", dataLabels.showPercentage ?? false),
    valueNode("showBubbleSize", false),
  ]);
}

function writeChartGroup(
  chart: XlsxCoreChartRecord,
  sheetNames: readonly string[],
  categoryAxisId: number,
  valueAxisId: number,
): XmlElementNode {
  const series = chart.series.map((item, index) => writeSeries(item, index, chart.type, sheetNames));
  const labels = chart.dataLabels ? [writeDataLabels(chart.dataLabels)] : [];
  const axes = chart.type === "pie" || chart.type === "doughnut"
    ? []
    : [valueNode("axId", categoryAxisId), valueNode("axId", valueAxisId)];
  if (chart.type === "column" || chart.type === "bar") {
    return c("barChart", [], [
      valueNode("barDir", chart.type === "bar" ? "bar" : "col"),
      valueNode("grouping", "clustered"),
      valueNode("varyColors", false),
      ...series,
      ...labels,
      valueNode("gapWidth", 150),
      valueNode("overlap", 0),
      ...axes,
    ]);
  }
  if (chart.type === "line") {
    return c("lineChart", [], [
      valueNode("grouping", "standard"),
      valueNode("varyColors", false),
      ...series,
      ...labels,
      valueNode("marker", true),
      valueNode("smooth", false),
      ...axes,
    ]);
  }
  if (chart.type === "area") {
    return c("areaChart", [], [
      valueNode("grouping", "standard"),
      valueNode("varyColors", false),
      ...series,
      ...labels,
      ...axes,
    ]);
  }
  if (chart.type === "pie") {
    return c("pieChart", [], [valueNode("varyColors", true), ...series, ...labels, valueNode("firstSliceAng", 0)]);
  }
  if (chart.type === "doughnut") {
    return c("doughnutChart", [], [
      valueNode("varyColors", true),
      ...series,
      ...labels,
      valueNode("firstSliceAng", 0),
      valueNode("holeSize", 50),
    ]);
  }
  return c("scatterChart", [], [
    valueNode("scatterStyle", "lineMarker"),
    valueNode("varyColors", false),
    ...series,
    ...labels,
    ...axes,
  ]);
}

function writeScaling(): XmlElementNode {
  return c("scaling", [], [valueNode("orientation", "minMax")]);
}

function writeCategoryAxis(
  chart: XlsxCoreChartRecord,
  categoryAxisId: number,
  valueAxisId: number,
): XmlElementNode {
  return c("catAx", [], [
    valueNode("axId", categoryAxisId),
    writeScaling(),
    valueNode("delete", !chart.showCategoryAxis),
    valueNode("axPos", chart.type === "bar" ? "l" : "b"),
    valueNode("majorTickMark", "none"),
    valueNode("minorTickMark", "none"),
    valueNode("tickLblPos", "nextTo"),
    valueNode("crossAx", valueAxisId),
    valueNode("crosses", "autoZero"),
    valueNode("auto", true),
    valueNode("lblAlgn", "ctr"),
    valueNode("lblOffset", 100),
    valueNode("noMultiLvlLbl", false),
  ]);
}

function writeValueAxis(
  chart: XlsxCoreChartRecord,
  axisId: number,
  crossingAxisId: number,
  position: "b" | "l",
): XmlElementNode {
  return c("valAx", [], [
    valueNode("axId", axisId),
    writeScaling(),
    valueNode("delete", !chart.showValueAxis),
    valueNode("axPos", position),
    ...(chart.showGridlines ? [c("majorGridlines")] : []),
    c("numFmt", [attr("formatCode", "General"), attr("sourceLinked", "1")]),
    valueNode("majorTickMark", "none"),
    valueNode("minorTickMark", "none"),
    valueNode("tickLblPos", "nextTo"),
    valueNode("crossAx", crossingAxisId),
    valueNode("crosses", "autoZero"),
    valueNode("crossBetween", "between"),
  ]);
}

function writeTitle(chart: XlsxCoreChartRecord, sheetNames: readonly string[]): XmlElementNode | undefined {
  if (!chart.showTitle || (!chart.title && !chart.titleSource)) return undefined;
  const text = chart.titleSource
    ? c("tx", [], [formulaReference("strRef", cellFormula(chart.titleSource, sheetNames))])
    : c("tx", [], [c("rich", [], [
        a("bodyPr"),
        a("lstStyle"),
        a("p", [], [a("r", [], [
          a("rPr", [attr("lang", "en-US")]),
          a("t", [], [{ type: "text", value: chart.title ?? "" }]),
        ])]),
      ])]);
  return c("title", [], [text, c("layout"), valueNode("overlay", false)]);
}

function writeLegend(chart: XlsxCoreChartRecord): XmlElementNode | undefined {
  if (!chart.showLegend) return undefined;
  const position = chart.legendPosition === "bottom" ? "b"
    : chart.legendPosition === "left" ? "l"
      : chart.legendPosition === "top" ? "t"
        : chart.legendPosition === "topRight" ? "tr" : "r";
  return c("legend", [], [
    valueNode("legendPos", position),
    c("layout"),
    valueNode("overlay", chart.legendOverlay ?? false),
  ]);
}

export function writeSpreadsheetMlChart(
  chart: XlsxCoreChartRecord,
  sheetNames: readonly string[],
  chartIndex: number,
): Uint8Array {
  if (!CHART_TYPES.has(chart.type) || chart.series.length === 0 || chart.series.length > MAX_CHART_SERIES) {
    invalidFile("A chart has an invalid type or series count.");
  }
  const categoryAxisId = 100_000 + chartIndex * 10;
  const valueAxisId = categoryAxisId + 1;
  const group = writeChartGroup(chart, sheetNames, categoryAxisId, valueAxisId);
  const axes = chart.type === "pie" || chart.type === "doughnut"
    ? []
    : chart.type === "scatter"
      ? [
          writeValueAxis(chart, categoryAxisId, valueAxisId, "b"),
          writeValueAxis(chart, valueAxisId, categoryAxisId, "l"),
        ]
      : [
          writeCategoryAxis(chart, categoryAxisId, valueAxisId),
          writeValueAxis(chart, valueAxisId, categoryAxisId, chart.type === "bar" ? "b" : "l"),
        ];
  const title = writeTitle(chart, sheetNames);
  const legend = writeLegend(chart);
  return writeXml(c("chartSpace", [], [
    valueNode("date1904", false),
    valueNode("lang", "en-US"),
    valueNode("roundedCorners", false),
    c("chart", [], [
      ...(title ? [title] : []),
      valueNode("autoTitleDeleted", !title),
      c("plotArea", [], [c("layout"), group, ...axes]),
      ...(legend ? [legend] : []),
      valueNode("plotVisOnly", !(chart.includeHiddenRows ?? false)),
      valueNode("dispBlanksAs", chart.blankCellMode === "zero"
        ? "zero" : chart.blankCellMode === "connect" ? "span" : "gap"),
      valueNode("showDLblsOverMax", false),
    ]),
  ]));
}
