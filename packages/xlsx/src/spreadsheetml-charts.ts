import {readXstringAttribute, readXstringText} from "./spreadsheetml-xstring";
import {writeXstringXml as writeXml} from "./spreadsheetml-xstring";
import {tokenizeXml} from "./spreadsheetml-xml";
import { colToLetter, labelToCoord } from "./spreadsheet-primitives";
import {
  type XmlElementNode,
  type XmlStartElementToken,
  type XmlWriteAttribute,
  type XmlWriteNode,
} from "@msheet/ooxml";
import type {
  XlsxCoreChartAreaStyleRecord,
  XlsxCoreChartAxisRecord,
  XlsxCoreChartCellReferenceRecord,
  XlsxCoreChartFillStyleRecord,
  XlsxCoreChartLineStyleRecord,
  XlsxCoreChartMarkerStyleRecord,
  XlsxCoreChartRangeReferenceRecord,
  XlsxCoreChartRecord,
  XlsxCoreChartSeriesRecord,
  XlsxCoreChartSeriesStyleRecord,
  XlsxCoreChartTextRecord,
  XlsxCoreChartTextStyleRecord,
  XlsxCoreChartType,
  XlsxCoreCellRecord,
  XlsxCoreCellValue,
  XlsxCoreMergeRecord,
  XlsxCoreWorkbookRecord,
} from "./xlsx-core-records";
import { CHART_NAMESPACE, DRAWING_NAMESPACE } from "./spreadsheetml-drawings";
import type { SpreadsheetMlTheme } from "./spreadsheetml-theme";
import {
  XlsxWorkbookFormatError,
  type XlsxCompatibilityWarningCode,
} from "./xlsx-workbook";

const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;
const MAX_CHART_SERIES = 1_000;
const MAX_CHART_CACHE_POINTS = 1_048_576;
const MAX_CHART_GRADIENT_STOPS = 256;
const DAY_MILLISECONDS = 24 * 60 * 60 * 1_000;
const EXCEL_1900_EPOCH_MILLISECONDS = Date.UTC(1899, 11, 31);
const EXCEL_1904_EPOCH_MILLISECONDS = Date.UTC(1904, 0, 1);
const CHART_SCHEME_COLOR_INDEX = new Map<string, number>([
  ["dk1", 0],
  ["tx1", 0],
  ["lt1", 1],
  ["bg1", 1],
  ["dk2", 2],
  ["tx2", 2],
  ["lt2", 3],
  ["bg2", 3],
  ["accent1", 4],
  ["accent2", 5],
  ["accent3", 6],
  ["accent4", 7],
  ["accent5", 8],
  ["accent6", 9],
  ["hlink", 10],
  ["folHlink", 11],
]);
const CHART_SYSTEM_COLORS: Readonly<Record<string, string>> = {
  "3dDkShadow": "#404040",
  "3dLight": "#e3e3e3",
  activeBorder: "#b4b4b4",
  activeCaption: "#99b4d1",
  appWorkspace: "#ababab",
  background: "#000000",
  btnFace: "#f0f0f0",
  btnHighlight: "#ffffff",
  btnShadow: "#a0a0a0",
  btnText: "#000000",
  captionText: "#000000",
  gradientActiveCaption: "#b9d1ea",
  gradientInactiveCaption: "#d7e4f2",
  grayText: "#6d6d6d",
  highlight: "#3399ff",
  highlightText: "#ffffff",
  hotLight: "#0066cc",
  inactiveBorder: "#f4f7fc",
  inactiveCaption: "#bfcddb",
  inactiveCaptionText: "#000000",
  infoBk: "#ffffe1",
  infoText: "#000000",
  menu: "#f0f0f0",
  menuBar: "#f0f0f0",
  menuHighlight: "#3399ff",
  menuText: "#000000",
  scrollBar: "#c8c8c8",
  window: "#ffffff",
  windowFrame: "#646464",
  windowText: "#000000",
};
const CHART_PRESET_COLORS: Readonly<Record<string, string>> = {
  aliceBlue: "#f0f8ff",
  antiqueWhite: "#faebd7",
  aqua: "#00ffff",
  aquamarine: "#7fffd4",
  azure: "#f0ffff",
  beige: "#f5f5dc",
  bisque: "#ffe4c4",
  black: "#000000",
  blanchedAlmond: "#ffebcd",
  blue: "#0000ff",
  blueViolet: "#8a2be2",
  brown: "#a52a2a",
  burlyWood: "#deb887",
  cadetBlue: "#5f9ea0",
  chartreuse: "#7fff00",
  chocolate: "#d2691e",
  coral: "#ff7f50",
  cornflowerBlue: "#6495ed",
  cornsilk: "#fff8dc",
  crimson: "#dc143c",
  cyan: "#00ffff",
  dkBlue: "#00008b",
  dkCyan: "#008b8b",
  dkGoldenrod: "#b8860b",
  dkGray: "#a9a9a9",
  dkGreen: "#006400",
  dkKhaki: "#bdb76b",
  dkMagenta: "#8b008b",
  dkOliveGreen: "#556b2f",
  dkOrange: "#ff8c00",
  dkOrchid: "#9932cc",
  dkRed: "#8b0000",
  dkSalmon: "#e9967a",
  dkSeaGreen: "#8fbc8f",
  dkSlateBlue: "#483d8b",
  dkSlateGray: "#2f4f4f",
  dkTurquoise: "#00ced1",
  dkViolet: "#9400d3",
  deepPink: "#ff1493",
  deepSkyBlue: "#00bfff",
  dimGray: "#696969",
  dodgerBlue: "#1e90ff",
  firebrick: "#b22222",
  floralWhite: "#fffaf0",
  forestGreen: "#228b22",
  fuchsia: "#ff00ff",
  gainsboro: "#dcdcdc",
  ghostWhite: "#f8f8ff",
  gold: "#ffd700",
  goldenrod: "#daa520",
  gray: "#808080",
  green: "#008000",
  greenYellow: "#adff2f",
  honeydew: "#f0fff0",
  hotPink: "#ff69b4",
  indianRed: "#cd5c5c",
  indigo: "#4b0082",
  ivory: "#fffff0",
  khaki: "#f0e68c",
  lavender: "#e6e6fa",
  lavenderBlush: "#fff0f5",
  lawnGreen: "#7cfc00",
  lemonChiffon: "#fffacd",
  ltBlue: "#add8e6",
  ltCoral: "#f08080",
  ltCyan: "#e0ffff",
  ltGoldenrodYellow: "#fafad2",
  ltGray: "#d3d3d3",
  ltGreen: "#90ee90",
  ltPink: "#ffb6c1",
  ltSalmon: "#ffa07a",
  ltSeaGreen: "#20b2aa",
  ltSkyBlue: "#87cefa",
  ltSlateGray: "#778899",
  ltSteelBlue: "#b0c4de",
  ltYellow: "#ffffe0",
  lime: "#00ff00",
  limeGreen: "#32cd32",
  linen: "#faf0e6",
  magenta: "#ff00ff",
  maroon: "#800000",
  medAquamarine: "#66cdaa",
  medBlue: "#0000cd",
  medOrchid: "#ba55d3",
  medPurple: "#9370db",
  medSeaGreen: "#3cb371",
  medSlateBlue: "#7b68ee",
  medSpringGreen: "#00fa9a",
  medTurquoise: "#48d1cc",
  medVioletRed: "#c71585",
  midnightBlue: "#191970",
  mintCream: "#f5fffa",
  mistyRose: "#ffe4e1",
  moccasin: "#ffe4b5",
  navajoWhite: "#ffdead",
  navy: "#000080",
  oldLace: "#fdf5e6",
  olive: "#808000",
  oliveDrab: "#6b8e23",
  orange: "#ffa500",
  orangeRed: "#ff4500",
  orchid: "#da70d6",
  paleGoldenrod: "#eee8aa",
  paleGreen: "#98fb98",
  paleTurquoise: "#afeeee",
  paleVioletRed: "#db7093",
  papayaWhip: "#ffefd5",
  peachPuff: "#ffdab9",
  peru: "#cd853f",
  pink: "#ffc0cb",
  plum: "#dda0dd",
  powderBlue: "#b0e0e6",
  purple: "#800080",
  red: "#ff0000",
  rosyBrown: "#bc8f8f",
  royalBlue: "#4169e1",
  saddleBrown: "#8b4513",
  salmon: "#fa8072",
  sandyBrown: "#f4a460",
  seaGreen: "#2e8b57",
  seaShell: "#fff5ee",
  sienna: "#a0522d",
  silver: "#c0c0c0",
  skyBlue: "#87ceeb",
  slateBlue: "#6a5acd",
  slateGray: "#708090",
  snow: "#fffafa",
  springGreen: "#00ff7f",
  steelBlue: "#4682b4",
  tan: "#d2b48c",
  teal: "#008080",
  thistle: "#d8bfd8",
  tomato: "#ff6347",
  turquoise: "#40e0d0",
  violet: "#ee82ee",
  wheat: "#f5deb3",
  white: "#ffffff",
  whiteSmoke: "#f5f5f5",
  yellow: "#ffff00",
  yellowGreen: "#9acd32",
};
const CHART_TYPES = new Set<XlsxCoreChartType>([
  "column",
  "bar",
  "line",
  "area",
  "pie",
  "doughnut",
  "scatter",
  "bubble",
]);

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

interface MutableSeries {
  index?: number;
  order?: number;
  name?: string;
  nameSource?: XlsxCoreChartCellReferenceRecord;
  categorySource?: XlsxCoreChartRangeReferenceRecord;
  valuesSource?: XlsxCoreChartRangeReferenceRecord;
  xValuesSource?: XlsxCoreChartRangeReferenceRecord;
  bubbleSizeSource?: XlsxCoreChartRangeReferenceRecord;
  style?: MutableSeriesStyle;
}

interface FormulaCapture {
  kind: "title" | "axisTitle" | "name" | "category" | "values" | "xValues" | "bubbleSizes";
  text: string;
}

interface ChartWriteContext {
  readonly workbook: XlsxCoreWorkbookRecord;
  readonly sheetNames: readonly string[];
  readonly cellsBySheet: readonly ReadonlyMap<string, XlsxCoreCellRecord>[];
}

interface ChartCacheValidationPoint {
  index?: number;
  valueSeen: boolean;
}

interface ChartCacheValidationState {
  readonly kind: "string" | "number";
  readonly indexes: Set<number>;
  pointCount?: number;
  pointCountSeen: boolean;
  formatCodeSeen: boolean;
  point: ChartCacheValidationPoint | null;
}

interface ChartCacheTextCapture {
  readonly target: "formatCode" | "pointValue";
  text: string;
}

interface TextCapture {
  text: string;
  target: "title" | "axisTitle" | "seriesName" | "separator";
}

interface MutableDataLabels {
  position?: "bestFit" | "center" | "insideBase" | "insideEnd" | "outsideEnd";
  showCategoryName?: boolean;
  showLegendKey?: boolean;
  showPercentage?: boolean;
  showSeriesName?: boolean;
  showValue?: boolean;
  numberFormat?: string;
  separator?: string;
  style?: MutableTextStyle;
}

interface MutableFillStyle {
  color?: string;
  transparency?: number;
}

interface MutableLineStyle extends MutableFillStyle {
  width?: number;
  dash?: XlsxCoreChartLineStyleRecord["dash"];
}

interface MutableShapeStyle {
  fill?: MutableFillStyle;
  line?: MutableLineStyle;
}

interface MutableMarkerStyle extends MutableShapeStyle {
  shape?: XlsxCoreChartMarkerStyleRecord["shape"];
  size?: number;
}

interface MutableSeriesStyle extends MutableShapeStyle {
  color?: string;
  marker?: MutableMarkerStyle;
}

interface MutableTextStyle {
  bold?: boolean;
  color?: string;
  fontFamily?: string;
  fontSize?: number;
  italic?: boolean;
}

interface MutableChartText {
  text?: string;
  source?: XlsxCoreChartCellReferenceRecord;
  style?: MutableTextStyle;
}

interface MutableGridlineStyle extends MutableShapeStyle {}

interface MutableAxis {
  elementName: "catAx" | "dateAx" | "valAx";
  id?: number;
  crossAxisId?: number;
  deleted: boolean;
  axisType?: XlsxCoreChartAxisRecord["axisType"];
  crossesAt?: XlsxCoreChartAxisRecord["crossesAt"];
  labelRotation?: number;
  logarithmic?: boolean;
  logBase?: number;
  majorGridlines?: MutableGridlineStyle;
  majorUnit?: number;
  maximum?: number;
  minimum?: number;
  minorGridlines?: MutableGridlineStyle;
  minorUnit?: number;
  numberFormat?: string;
  position?: XlsxCoreChartAxisRecord["position"];
  reverse?: boolean;
  title?: MutableChartText;
}

interface ParsedSeries {
  readonly record: XlsxCoreChartSeriesRecord;
  readonly index?: number;
  readonly order?: number;
  readonly sequence: number;
}

interface MutableChartGroup {
  readonly localName:
    | "barChart"
    | "lineChart"
    | "areaChart"
    | "pieChart"
    | "doughnutChart"
    | "scatterChart"
    | "bubbleChart";
  readonly axisIds: number[];
  readonly series: ParsedSeries[];
  barDirection?: string;
}

interface ResolvedChartGroup {
  readonly group: MutableChartGroup;
  readonly type: XlsxCoreChartType;
  readonly axisGroup: "primary" | "secondary";
}

interface MutableDataPoint {
  index?: number;
  style?: MutableSeriesStyle;
}

interface ActiveColorTarget {
  fill?: MutableFillStyle;
  text?: MutableTextStyle;
}

interface MutableGradientStop {
  readonly fill: MutableFillStyle;
  readonly position: number;
}

interface ActiveGradientFill {
  readonly target: ActiveColorTarget;
  readonly stops: MutableGradientStop[];
  currentStop: MutableGradientStop | null;
}

interface ActivePatternFill {
  readonly target: ActiveColorTarget;
  readonly foreground: MutableFillStyle;
  readonly background: MutableFillStyle;
  readonly preset?: string;
}

export interface SpreadsheetMlChartWarningSink {
  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void;
}

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function plainAttribute(token: XmlStartElementToken, localName: string): string | undefined {
  return readXstringAttribute(token, localName);
}

function parseBoolean(value: string | undefined, fallback: boolean): boolean {
  if (value === undefined) return fallback;
  if (value === "1" || value === "true") return true;
  if (value === "0" || value === "false") return false;
  return invalidFile(`A chart boolean is invalid: ${JSON.stringify(value)}.`);
}

function parseFiniteNumber(
  value: string | undefined,
  label: string,
  options: { minimum?: number; maximum?: number; positive?: boolean } = {},
): number {
  if (value === undefined || value.trim() === "") invalidFile(`${label} is missing.`);
  const parsed = Number(value);
  if (
    !Number.isFinite(parsed)
    || (options.positive && parsed <= 0)
    || (options.minimum !== undefined && parsed < options.minimum)
    || (options.maximum !== undefined && parsed > options.maximum)
  ) invalidFile(`${label} is invalid.`);
  return parsed;
}

function parseSrgbColor(value: string | undefined): string {
  if (!value || !/^[0-9a-f]{6}$/i.test(value)) invalidFile("A chart color is invalid.");
  return `#${value.toLowerCase()}`;
}

function activeChartColor(target: ActiveColorTarget): string | undefined {
  return target.fill?.color ?? target.text?.color;
}

function setActiveChartColor(target: ActiveColorTarget, color: string): void {
  if (target.fill) target.fill.color = color;
  if (target.text) target.text.color = color;
}

function resolveChartSchemeColor(
  value: string | undefined,
  theme: SpreadsheetMlTheme | undefined,
): string | undefined {
  if (!value) invalidFile("A chart scheme color is missing its value.");
  const index = CHART_SCHEME_COLOR_INDEX.get(value);
  return index === undefined ? undefined : theme?.colors[index];
}

function resolveChartSystemColor(token: XmlStartElementToken): string | undefined {
  const value = plainAttribute(token, "val");
  if (!value) invalidFile("A chart system color is missing its value.");
  const fallback = plainAttribute(token, "lastClr");
  if (fallback !== undefined) return parseSrgbColor(fallback);
  return Object.prototype.hasOwnProperty.call(CHART_SYSTEM_COLORS, value)
    ? CHART_SYSTEM_COLORS[value]
    : undefined;
}

function resolveChartPresetColor(value: string | undefined): string | undefined {
  if (!value) invalidFile("A chart preset color is missing its value.");
  return Object.prototype.hasOwnProperty.call(CHART_PRESET_COLORS, value)
    ? CHART_PRESET_COLORS[value]
    : undefined;
}

function parseDrawingMlPercentage(value: string | undefined, label: string): number {
  if (value === undefined || value.trim() === "") invalidFile(`${label} is missing.`);
  const normalized = value.trim();
  const percentSyntax = normalized.endsWith("%");
  const parsed = Number(percentSyntax ? normalized.slice(0, -1) : normalized);
  const scaled = percentSyntax ? parsed * 1_000 : parsed;
  if (
    !Number.isFinite(scaled)
    || !Number.isInteger(scaled)
    || scaled < -2_147_483_648
    || scaled > 2_147_483_647
  ) invalidFile(`${label} is invalid.`);
  return scaled / 100_000;
}

function drawingMlHueToRgb(p: number, q: number, hue: number): number {
  let normalized = hue;
  if (normalized < 0) normalized += 1;
  if (normalized > 1) normalized -= 1;
  if (normalized < 1 / 6) return p + (q - p) * 6 * normalized;
  if (normalized < 1 / 2) return q;
  if (normalized < 2 / 3) return p + (q - p) * (2 / 3 - normalized) * 6;
  return p;
}

function applyDrawingMlLuminanceTransform(
  color: string,
  kind: "lumMod" | "lumOff",
  amount: number,
): string {
  const match = color.match(/^#([0-9a-f]{6})$/i);
  if (!match) invalidFile("A resolved chart color is invalid.");
  const red = Number.parseInt(match[1]!.slice(0, 2), 16) / 255;
  const green = Number.parseInt(match[1]!.slice(2, 4), 16) / 255;
  const blue = Number.parseInt(match[1]!.slice(4, 6), 16) / 255;
  const maximum = Math.max(red, green, blue);
  const minimum = Math.min(red, green, blue);
  let hue = 0;
  let saturation = 0;
  let luminance = (maximum + minimum) / 2;
  if (maximum !== minimum) {
    const delta = maximum - minimum;
    saturation = luminance > 0.5
      ? delta / (2 - maximum - minimum)
      : delta / (maximum + minimum);
    if (maximum === red) hue = (green - blue) / delta + (green < blue ? 6 : 0);
    else if (maximum === green) hue = (blue - red) / delta + 2;
    else hue = (red - green) / delta + 4;
    hue /= 6;
  }
  luminance = Math.min(1, Math.max(0, kind === "lumMod"
    ? luminance * amount
    : luminance + amount));
  let resolvedRed = luminance;
  let resolvedGreen = luminance;
  let resolvedBlue = luminance;
  if (saturation !== 0) {
    const q = luminance < 0.5
      ? luminance * (1 + saturation)
      : luminance + saturation - luminance * saturation;
    const p = 2 * luminance - q;
    resolvedRed = drawingMlHueToRgb(p, q, hue + 1 / 3);
    resolvedGreen = drawingMlHueToRgb(p, q, hue);
    resolvedBlue = drawingMlHueToRgb(p, q, hue - 1 / 3);
  }
  const channel = (component: number) => Math.round(Math.min(1, Math.max(0, component)) * 255)
    .toString(16)
    .padStart(2, "0");
  return `#${channel(resolvedRed)}${channel(resolvedGreen)}${channel(resolvedBlue)}`;
}

function applyDrawingMlTintOrShade(
  color: string,
  kind: "shade" | "tint",
  amount: number,
): string {
  const match = color.match(/^#([0-9a-f]{6})$/i);
  if (!match) invalidFile("A resolved chart color is invalid.");
  const factor = amount / 100_000;
  const channel = (start: number) => Math.round(
    kind === "tint" ? start + (255 - start) * factor : start * factor,
  ).toString(16).padStart(2, "0");
  const value = match[1]!;
  return `#${channel(Number.parseInt(value.slice(0, 2), 16))}${channel(Number.parseInt(value.slice(2, 4), 16))}${channel(Number.parseInt(value.slice(4, 6), 16))}`;
}

function chartFillTarget(
  activeShape: MutableShapeStyle | null,
  activeTextStyle: MutableTextStyle | null,
  stack: readonly ElementFrame[],
): ActiveColorTarget | undefined {
  if (activeShape) {
    if (hasAncestor(stack, "ln", DRAWING_NAMESPACE)) {
      activeShape.line ??= {};
      return { fill: activeShape.line };
    }
    activeShape.fill ??= {};
    return { fill: activeShape.fill };
  }
  return activeTextStyle ? { text: activeTextStyle } : undefined;
}

function mixChartColors(left: string, right: string, ratio: number): string {
  const leftMatch = left.match(/^#([0-9a-f]{6})$/i);
  const rightMatch = right.match(/^#([0-9a-f]{6})$/i);
  if (!leftMatch || !rightMatch) invalidFile("A chart fill contains an invalid resolved color.");
  const channel = (offset: number) => Math.round(
    Number.parseInt(leftMatch[1]!.slice(offset, offset + 2), 16) * (1 - ratio)
    + Number.parseInt(rightMatch[1]!.slice(offset, offset + 2), 16) * ratio,
  ).toString(16).padStart(2, "0");
  return `#${channel(0)}${channel(2)}${channel(4)}`;
}

function mixChartFills(
  left: MutableFillStyle,
  right: MutableFillStyle,
  ratio: number,
): MutableFillStyle | undefined {
  if (!left.color && !right.color) return undefined;
  if (!left.color) return { ...right };
  if (!right.color) return { ...left };
  const transparency = (left.transparency ?? 0) * (1 - ratio)
    + (right.transparency ?? 0) * ratio;
  return {
    color: mixChartColors(left.color, right.color, ratio),
    ...(transparency > 0 ? { transparency } : {}),
  };
}

function representativeGradientFill(
  stops: readonly MutableGradientStop[],
): MutableFillStyle | undefined {
  const resolved = stops
    .filter((stop) => stop.fill.color)
    .sort((left, right) => left.position - right.position);
  if (resolved.length === 0) return undefined;
  const midpoint = 50_000;
  const rightIndex = resolved.findIndex((stop) => stop.position >= midpoint);
  if (rightIndex < 0) return { ...resolved[resolved.length - 1]!.fill };
  if (rightIndex === 0) return { ...resolved[0]!.fill };
  const left = resolved[rightIndex - 1]!;
  const right = resolved[rightIndex]!;
  const width = right.position - left.position;
  return mixChartFills(left.fill, right.fill, width === 0 ? 1 : (midpoint - left.position) / width);
}

function patternForegroundRatio(preset: string | undefined): number {
  const percentage = preset?.match(/^pct(5|10|20|25|30|40|50|60|70|75|80|90)$/)?.[1];
  return percentage ? Number(percentage) / 100 : 0.5;
}

function representativePatternFill(pattern: ActivePatternFill): MutableFillStyle | undefined {
  if (!pattern.foreground.color && !pattern.background.color) return undefined;
  return mixChartFills(
    pattern.background.color ? pattern.background : { color: "#ffffff" },
    pattern.foreground.color ? pattern.foreground : { color: "#000000" },
    patternForegroundRatio(pattern.preset),
  );
}

function applyRepresentativeFill(
  target: ActiveColorTarget,
  fill: MutableFillStyle | undefined,
): void {
  if (!fill?.color) return;
  setActiveChartColor(target, fill.color);
  if (target.fill && fill.transparency !== undefined) {
    target.fill.transparency = fill.transparency;
  }
}

function parseMarkerShape(value: string | undefined): XlsxCoreChartMarkerStyleRecord["shape"] | undefined {
  return value === "auto" ? "automatic"
    : value === "circle" || value === "dash" || value === "diamond" || value === "dot"
      || value === "none" || value === "plus" || value === "square" || value === "star"
      || value === "triangle" || value === "x"
      ? value
      : undefined;
}

function parseDash(value: string | undefined): XlsxCoreChartLineStyleRecord["dash"] | undefined {
  if (value === "solid") return "solid";
  if (value === "dash" || value === "sysDash") return "dash";
  if (value === "dot" || value === "sysDot") return "dot";
  if (value === "dashDot" || value === "sysDashDot") return "dashDot";
  if (value === "lgDash") return "longDash";
  return undefined;
}

function chartAxisPosition(value: string | undefined): XlsxCoreChartAxisRecord["position"] | undefined {
  return value === "b" ? "bottom"
    : value === "l" ? "left"
      : value === "r" ? "right"
        : value === "t" ? "top" : undefined;
}

function finishChartText(text: MutableChartText | undefined): XlsxCoreChartTextRecord | undefined {
  if (!text) return undefined;
  const record: XlsxCoreChartTextRecord = {
    ...(text.text ? { text: text.text } : {}),
    ...(text.source ? { source: text.source } : {}),
    ...(hasProperties(text.style) ? { style: text.style } : {}),
  };
  return hasProperties(record) ? record : undefined;
}

function finishAxis(
  axis: MutableAxis,
  defaultPosition: XlsxCoreChartAxisRecord["position"],
  defaultCrossing: XlsxCoreChartAxisRecord["crossesAt"] = "zero",
): XlsxCoreChartAxisRecord | undefined {
  const title = finishChartText(axis.title);
  const record: XlsxCoreChartAxisRecord = {
    ...(axis.axisType === "date" ? { axisType: "date" as const } : {}),
    ...(axis.crossesAt !== undefined && axis.crossesAt !== defaultCrossing
      ? { crossesAt: axis.crossesAt }
      : {}),
    ...(axis.labelRotation !== undefined && axis.labelRotation !== 0
      ? { labelRotation: axis.labelRotation }
      : {}),
    ...(axis.logarithmic ? { logarithmic: true } : {}),
    ...(axis.logBase !== undefined ? { logBase: axis.logBase } : {}),
    ...(axis.majorGridlines?.line ? { majorGridlines: { line: axis.majorGridlines.line } } : {}),
    ...(axis.majorUnit !== undefined ? { majorUnit: axis.majorUnit } : {}),
    ...(axis.maximum !== undefined ? { maximum: axis.maximum } : {}),
    ...(axis.minimum !== undefined ? { minimum: axis.minimum } : {}),
    ...(axis.minorGridlines?.line ? { minorGridlines: { line: axis.minorGridlines.line } } : {}),
    ...(axis.minorUnit !== undefined ? { minorUnit: axis.minorUnit } : {}),
    ...(axis.numberFormat && axis.numberFormat !== "General" ? { numberFormat: axis.numberFormat } : {}),
    ...(axis.position && axis.position !== defaultPosition ? { position: axis.position } : {}),
    ...(axis.reverse ? { reverse: true } : {}),
    ...(title ? { title } : {}),
  };
  return Object.keys(record).length > 0 ? record : undefined;
}

function hasProperties(value: object | undefined): boolean {
  return !!value && Object.keys(value).length > 0;
}

function isFrame(frame: ElementFrame | undefined, localName: string, namespaceUri = CHART_NAMESPACE): boolean {
  return frame?.localName === localName && frame.namespaceUri === namespaceUri;
}

function hasAncestor(stack: readonly ElementFrame[], localName: string, namespaceUri = CHART_NAMESPACE): boolean {
  return stack.some((frame) => isFrame(frame, localName, namespaceUri));
}

function parseChartCacheInteger(
  value: string | undefined,
  label: string,
  maximum: number,
): number {
  const parsed = parseFiniteNumber(value, label, { minimum: 0 });
  if (!Number.isInteger(parsed) || parsed > maximum) invalidFile(`${label} is invalid.`);
  return parsed;
}

function validateSpreadsheetMlChartCaches(bytes: Uint8Array): void {
  const stack: ElementFrame[] = [];
  let cache: ChartCacheValidationState | null = null;
  let textCapture: ChartCacheTextCapture | null = null;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (textCapture) textCapture.text += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (cache && textCapture && isFrame(ended, textCapture.target === "formatCode" ? "formatCode" : "v")) {
        if (textCapture.target === "pointValue") {
          if (!cache.point) invalidFile("A chart cache value is outside a cache point.");
          if (cache.kind === "number") {
            const value = readXstringText(ended, textCapture.text).trim();
            if (
              value === ""
              || (!Number.isFinite(Number(value)) && !/^#[A-Z0-9/?!]+$/.test(value))
            ) {
              invalidFile("A numeric chart cache value is invalid.");
            }
          }
          cache.point.valueSeen = true;
        }
        textCapture = null;
      }
      if (cache && isFrame(ended, "pt")) {
        const point = cache.point;
        if (!point || point.index === undefined || !point.valueSeen) {
          invalidFile("A chart cache point is incomplete.");
        }
        if (cache.indexes.has(point.index)) invalidFile("A chart cache contains duplicate point indexes.");
        cache.indexes.add(point.index);
        if (cache.indexes.size > MAX_CHART_CACHE_POINTS) {
          throw new XlsxWorkbookFormatError("file-too-large", "A chart cache contains too many points.");
        }
        cache.point = null;
      }
      if (cache && isFrame(ended, cache.kind === "string" ? "strCache" : "numCache")) {
        const pointCount = cache.pointCount;
        if (pointCount !== undefined && [...cache.indexes].some((index) => index >= pointCount)) {
          invalidFile("A chart cache point index is outside its point count.");
        }
        cache = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (token.name.namespaceUri === CHART_NAMESPACE) {
      const localName = token.name.localName;
      if (localName === "strCache" || localName === "numCache") {
        if (cache) invalidFile("Chart caches cannot be nested.");
        const kind = localName === "strCache" ? "string" : "number";
        if (!isFrame(parent, kind === "string" ? "strRef" : "numRef")) {
          invalidFile("A chart cache has an invalid parent reference.");
        }
        cache = {
          kind,
          indexes: new Set<number>(),
          pointCountSeen: false,
          formatCodeSeen: false,
          point: null,
        };
      } else if (cache && localName === "ptCount" && isFrame(parent, cache.kind === "string" ? "strCache" : "numCache")) {
        if (cache.pointCountSeen) invalidFile("A chart cache contains duplicate point counts.");
        const rawCount = plainAttribute(token, "val");
        const count = parseFiniteNumber(rawCount, "A chart cache point count", { minimum: 0 });
        if (!Number.isInteger(count)) invalidFile("A chart cache point count is invalid.");
        if (count > MAX_CHART_CACHE_POINTS) {
          throw new XlsxWorkbookFormatError("file-too-large", "A chart cache contains too many points.");
        }
        cache.pointCount = count;
        cache.pointCountSeen = true;
      } else if (cache && localName === "formatCode" && isFrame(parent, "numCache")) {
        if (cache.kind !== "number" || cache.formatCodeSeen) {
          invalidFile("A numeric chart cache contains duplicate format codes.");
        }
        cache.formatCodeSeen = true;
        textCapture = { target: "formatCode", text: "" };
      } else if (cache && localName === "pt" && isFrame(parent, cache.kind === "string" ? "strCache" : "numCache")) {
        if (cache.point) invalidFile("Chart cache points cannot be nested.");
        cache.point = {
          index: parseChartCacheInteger(
            plainAttribute(token, "idx"),
            "A chart cache point index",
            4_294_967_295,
          ),
          valueSeen: false,
        };
      } else if (cache && localName === "v" && isFrame(parent, "pt")) {
        if (!cache.point || cache.point.valueSeen || textCapture) {
          invalidFile("A chart cache point contains duplicate values.");
        }
        textCapture = { target: "pointValue", text: "" };
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }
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

function parsePivotChartSource(
  value: string,
  formatId: number,
  sheetNames: readonly string[],
): NonNullable<XlsxCoreChartRecord["pivotSource"]> {
  const qualifiedName = value.trim();
  if (!qualifiedName) invalidFile("A PivotChart source has an empty PivotTable name.");
  const separator = qualifiedName.lastIndexOf("!");
  if (separator < 0) {
    return { pivotTableName: qualifiedName, formatId };
  }
  let sheetName = qualifiedName.slice(0, separator).trim();
  const pivotTableName = qualifiedName.slice(separator + 1).trim();
  if (!pivotTableName) invalidFile("A PivotChart source has an empty PivotTable name.");
  if (sheetName.startsWith("'") && sheetName.endsWith("'")) {
    sheetName = sheetName.slice(1, -1).replace(/''/g, "'");
  }
  sheetName = sheetName.replace(/^\[[^\]]*\]/, "");
  const normalized = sheetName.normalize("NFC").toLocaleLowerCase();
  const sheetIndex = sheetNames.findIndex((candidate) => (
    candidate.normalize("NFC").toLocaleLowerCase() === normalized
  ));
  if (sheetIndex < 0) {
    invalidFile(`A PivotChart targets a missing worksheet: ${JSON.stringify(sheetName)}.`);
  }
  return { sheetIndex, pivotTableName, formatId };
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
    ...(item.bubbleSizeSource ? [item.bubbleSizeSource] : []),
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

function chartTypeFromGroup(
  localName: MutableChartGroup["localName"],
  barDirection: string | undefined,
): XlsxCoreChartType {
  if (localName === "barChart") return barDirection === "bar" ? "bar" : "column";
  if (localName === "lineChart") return "line";
  if (localName === "areaChart") return "area";
  if (localName === "pieChart") return "pie";
  if (localName === "doughnutChart") return "doughnut";
  if (localName === "scatterChart") return "scatter";
  return "bubble";
}

function isAxialChartType(type: XlsxCoreChartType): boolean {
  return type !== "pie" && type !== "doughnut";
}

function isNumericXYChartType(type: XlsxCoreChartType): boolean {
  return type === "scatter" || type === "bubble";
}

function comboTypeIsCompatible(
  baseType: XlsxCoreChartType,
  seriesType: XlsxCoreChartType,
): boolean {
  if (baseType === "pie" || baseType === "doughnut") return seriesType === baseType;
  if (baseType === "bubble") return seriesType === "bubble";
  if (baseType === "bar") return seriesType === "bar" || seriesType === "line";
  if (baseType === "scatter") return seriesType === "scatter";
  return seriesType === "column"
    || seriesType === "line"
    || seriesType === "area"
    || seriesType === "scatter";
}

function inferComboBaseType(types: readonly XlsxCoreChartType[]): XlsxCoreChartType | undefined {
  if (types.length === 0) return undefined;
  if (types.includes("pie") || types.includes("doughnut")) {
    return types.every((type) => type === types[0]) ? types[0] : undefined;
  }
  if (types.includes("bubble")) {
    return types.every((type) => type === "bubble") ? "bubble" : undefined;
  }
  if (types.includes("bar")) return types.every((type) => type === "bar" || type === "line")
    ? "bar"
    : undefined;
  return types.find((type) => type !== "scatter") ?? "scatter";
}

function parseAxisId(value: string | undefined, label: string): number {
  const parsed = parseFiniteNumber(value, label, { minimum: 0, maximum: 4_294_967_295 });
  if (!Number.isInteger(parsed)) invalidFile(`${label} is invalid.`);
  return parsed;
}

function axisPairKey(axisIds: readonly number[]): string {
  return axisIds.join(":");
}

export function parseSpreadsheetMlChart(
  bytes: Uint8Array,
  sheetNames: readonly string[],
  name: string,
  anchor: XlsxCoreChartRecord["anchor"],
  zIndex: number,
  warnings: SpreadsheetMlChartWarningSink,
  hostSheetName: string,
  theme?: SpreadsheetMlTheme,
): XlsxCoreChartRecord | undefined {
  validateSpreadsheetMlChartCaches(bytes);
  const stack: ElementFrame[] = [];
  const groups: MutableChartGroup[] = [];
  let rootSeen = false;
  let chartSeen = false;
  let currentGroup: MutableChartGroup | null = null;
  let currentSeries: MutableSeries | null = null;
  let seriesSequence = 0;
  let formulaCapture: FormulaCapture | null = null;
  let textCapture: TextCapture | null = null;
  let pivotSourceSeen = false;
  let pivotSourceName = "";
  let pivotSourceNameCapture = false;
  let pivotSourceFormatId: number | undefined;
  let title = "";
  let titleSource: XlsxCoreChartCellReferenceRecord | undefined;
  let titleSeen = false;
  let autoTitleDeleted = false;
  let showLegend = false;
  let legendPosition: XlsxCoreChartRecord["legendPosition"];
  let legendOverlay: boolean | undefined;
  let legendStyle: MutableTextStyle | undefined;
  const categoryAxes: MutableAxis[] = [];
  const valueAxes: MutableAxis[] = [];
  let currentAxis: MutableAxis | null = null;
  let showGridlines = false;
  let blankCellMode: XlsxCoreChartRecord["blankCellMode"];
  let includeHiddenRows = false;
  const dataLabels: MutableDataLabels = {};
  let dataLabelsSeen = false;
  let titleOverlay: boolean | undefined;
  let titleStyle: MutableTextStyle | undefined;
  let chartAreaStyle: MutableShapeStyle | undefined;
  let plotAreaStyle: MutableShapeStyle | undefined;
  const categoryStyles: MutableSeriesStyle[] = [];
  let currentPoint: MutableDataPoint | null = null;
  let activeShape: MutableShapeStyle | null = null;
  let activeTextStyle: MutableTextStyle | null = null;
  let activeColorTarget: ActiveColorTarget | null = null;
  let activeGradientFill: ActiveGradientFill | null = null;
  let activePatternFill: ActivePatternFill | null = null;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (formulaCapture) formulaCapture.text += token.value;
      if (textCapture) textCapture.text += token.value;
      if (pivotSourceNameCapture) pivotSourceName += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (pivotSourceNameCapture && isFrame(ended, "name")) {
        pivotSourceName = readXstringText(ended, pivotSourceName);
        pivotSourceNameCapture = false;
      }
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
        else if (formulaCapture.kind === "axisTitle") {
          if (!currentAxis) invalidFile("A chart axis title formula is outside an axis.");
          currentAxis.title ??= {};
          currentAxis.title.source = asCellReference(reference);
        }
        else if (!currentSeries) invalidFile("A chart series formula is outside a series.");
        else if (formulaCapture.kind === "name") currentSeries.nameSource = asCellReference(reference);
        else if (formulaCapture.kind === "category") currentSeries.categorySource = reference;
        else if (formulaCapture.kind === "xValues") currentSeries.xValuesSource = reference;
        else if (formulaCapture.kind === "bubbleSizes") currentSeries.bubbleSizeSource = reference;
        else currentSeries.valuesSource = reference;
        formulaCapture = null;
      }
      if (
        textCapture
        && (
          isFrame(ended, "t", DRAWING_NAMESPACE)
          || (textCapture.target === "seriesName" && isFrame(ended, "v"))
          || (textCapture.target === "separator" && isFrame(ended, "separator"))
        )
      ) {
        const value = readXstringText(ended, textCapture.text);
        if (textCapture.target === "title") title += value;
        else if (textCapture.target === "axisTitle" && currentAxis) {
          currentAxis.title ??= {};
          currentAxis.title.text = `${currentAxis.title.text ?? ""}${value}`;
        } else if (textCapture.target === "separator") dataLabels.separator = value;
        else if (currentSeries) currentSeries.name = `${currentSeries.name ?? ""}${value}`;
        textCapture = null;
      }
      if (currentPoint && isFrame(ended, "dPt")) {
        if (currentPoint.index !== undefined && currentPoint.style) {
          categoryStyles[currentPoint.index] = currentPoint.style;
        }
        currentPoint = null;
      }
      if (currentSeries && isFrame(ended, "ser")) {
        if (!currentGroup) invalidFile("A chart series is outside a chart group.");
        if (!currentSeries.valuesSource) invalidFile("A chart series is missing its values formula.");
        if (currentGroup.localName === "bubbleChart") {
          if (!currentSeries.xValuesSource) {
            invalidFile("A bubble chart series is missing its x-values formula.");
          }
          if (!currentSeries.bubbleSizeSource) {
            invalidFile("A bubble chart series is missing its bubble-size formula.");
          }
        }
        currentGroup.series.push({
          record: {
            ...(currentSeries.name?.trim() ? { name: currentSeries.name.trim() } : {}),
            ...(currentSeries.nameSource ? { nameSource: currentSeries.nameSource } : {}),
            ...(currentSeries.categorySource ? { categorySource: currentSeries.categorySource } : {}),
            valuesSource: currentSeries.valuesSource,
            ...(currentSeries.xValuesSource ? { xValuesSource: currentSeries.xValuesSource } : {}),
            ...(currentSeries.bubbleSizeSource
              ? { bubbleSizeSource: currentSeries.bubbleSizeSource }
              : {}),
            ...(currentSeries.style ? { style: currentSeries.style } : {}),
          },
          ...(currentSeries.index !== undefined ? { index: currentSeries.index } : {}),
          ...(currentSeries.order !== undefined ? { order: currentSeries.order } : {}),
          sequence: seriesSequence,
        });
        seriesSequence += 1;
        if (seriesSequence > MAX_CHART_SERIES) {
          throw new XlsxWorkbookFormatError("file-too-large", "A chart contains too many series.");
        }
        currentSeries = null;
      }
      if (
        currentGroup
        && ended?.namespaceUri === CHART_NAMESPACE
        && ended.localName === currentGroup.localName
      ) {
        groups.push(currentGroup);
        currentGroup = null;
      }
      if (
        currentAxis
        && ended?.namespaceUri === CHART_NAMESPACE
        && ended.localName === currentAxis.elementName
      ) {
        if (currentAxis.elementName === "valAx") valueAxes.push(currentAxis);
        else categoryAxes.push(currentAxis);
        currentAxis = null;
      }
      if (activeGradientFill && isFrame(ended, "gs", DRAWING_NAMESPACE)) {
        activeGradientFill.currentStop = null;
        activeColorTarget = null;
      }
      if (activeGradientFill && isFrame(ended, "gradFill", DRAWING_NAMESPACE)) {
        const fill = representativeGradientFill(activeGradientFill.stops);
        applyRepresentativeFill(activeGradientFill.target, fill);
        warnings.add(
          "charts",
          fill
            ? "A chart gradient or pattern fill was normalized to a representative solid RGB color."
            : "A chart gradient or pattern fill could not be resolved and uses the supported model default.",
          hostSheetName,
        );
        activeGradientFill = null;
        activeColorTarget = null;
      }
      if (
        activePatternFill
        && (isFrame(ended, "fgClr", DRAWING_NAMESPACE) || isFrame(ended, "bgClr", DRAWING_NAMESPACE))
      ) activeColorTarget = null;
      if (activePatternFill && isFrame(ended, "pattFill", DRAWING_NAMESPACE)) {
        const fill = representativePatternFill(activePatternFill);
        applyRepresentativeFill(activePatternFill.target, fill);
        warnings.add(
          "charts",
          fill
            ? "A chart gradient or pattern fill was normalized to a representative solid RGB color."
            : "A chart gradient or pattern fill could not be resolved and uses the supported model default.",
          hostSheetName,
        );
        activePatternFill = null;
        activeColorTarget = null;
      }
      if (ended?.namespaceUri === CHART_NAMESPACE && ended.localName === "spPr") {
        activeShape = null;
        activeColorTarget = null;
      }
      if (
        ended?.namespaceUri === DRAWING_NAMESPACE
        && (ended.localName === "rPr" || ended.localName === "defRPr")
      ) activeTextStyle = null;
      if (ended?.namespaceUri === DRAWING_NAMESPACE && ended.localName === "solidFill") {
        activeColorTarget = null;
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
      if (localName === "pivotSource" && isFrame(parent, "chartSpace")) {
        if (pivotSourceSeen) invalidFile("A chart contains duplicate PivotChart sources.");
        pivotSourceSeen = true;
      }
      if (localName === "name" && isFrame(parent, "pivotSource")) {
        if (pivotSourceNameCapture || pivotSourceName) {
          invalidFile("A PivotChart source contains duplicate names.");
        }
        pivotSourceNameCapture = true;
      }
      if (localName === "fmtId" && isFrame(parent, "pivotSource")) {
        if (pivotSourceFormatId !== undefined) {
          invalidFile("A PivotChart source contains duplicate format identifiers.");
        }
        pivotSourceFormatId = parseAxisId(
          plainAttribute(token, "val"),
          "A PivotChart format identifier",
        );
      }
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
          || localName === "bubbleChart"
        )
      ) {
        if (currentGroup) invalidFile("Chart groups cannot be nested.");
        currentGroup = {
          localName,
          axisIds: [],
          series: [],
        };
      } else if (isFrame(parent, "plotArea") && /Chart$/.test(localName)) {
        warnings.add("charts", "An unsupported chart family was not imported.", hostSheetName);
        return undefined;
      }
      if (localName === "barDir" && currentGroup?.localName === "barChart") {
        currentGroup.barDirection = plainAttribute(token, "val");
      }
      if (localName === "bubble3D" && currentGroup?.localName === "bubbleChart") {
        if (parseBoolean(plainAttribute(token, "val"), false)) {
          warnings.add("charts", "3D bubble rendering was normalized to 2D.", hostSheetName);
        }
      }
      if (localName === "showNegBubbles" && currentGroup?.localName === "bubbleChart") {
        if (parseBoolean(plainAttribute(token, "val"), false)) {
          warnings.add("charts", "Negative bubbles are not supported and were hidden.", hostSheetName);
        }
      }
      if (localName === "sizeRepresents" && currentGroup?.localName === "bubbleChart") {
        const value = plainAttribute(token, "val");
        if (value !== undefined && value !== "area") {
          warnings.add("charts", "Bubble width sizing was normalized to area sizing.", hostSheetName);
        }
      }
      if (localName === "bubbleScale" && currentGroup?.localName === "bubbleChart") {
        const scale = parseFiniteNumber(plainAttribute(token, "val"), "A bubble chart scale", {
          minimum: 0,
          maximum: 300,
        });
        if (scale !== 100) {
          warnings.add("charts", "A custom bubble scale was normalized to the supported default.", hostSheetName);
        }
      }
      if (localName === "ser" && currentGroup && isFrame(parent, currentGroup.localName)) {
        if (currentSeries) invalidFile("Chart series cannot be nested.");
        currentSeries = {};
      }
      if (localName === "idx" && currentSeries && isFrame(parent, "ser")) {
        currentSeries.index = parseAxisId(plainAttribute(token, "val"), "A chart series index");
      }
      if (localName === "order" && currentSeries && isFrame(parent, "ser")) {
        currentSeries.order = parseAxisId(plainAttribute(token, "val"), "A chart series order");
      }
      if (localName === "dPt" && currentSeries && hasAncestor(stack, "ser")) {
        if (currentPoint) invalidFile("Chart data points cannot be nested.");
        currentPoint = {};
      }
      if (localName === "idx" && currentPoint && isFrame(parent, "dPt")) {
        const index = parseFiniteNumber(plainAttribute(token, "val"), "A chart data-point index", {
          minimum: 0,
          maximum: 100_000,
        });
        if (!Number.isInteger(index)) invalidFile("A chart data-point index is invalid.");
        currentPoint.index = index;
      }
      if (localName === "symbol" && currentSeries && hasAncestor(stack, "marker")) {
        const shape = parseMarkerShape(plainAttribute(token, "val"));
        if (!shape) {
          warnings.add("charts", "An unsupported chart marker shape was normalized.", hostSheetName);
        } else if (shape !== "automatic") {
          currentSeries.style ??= {};
          currentSeries.style.marker ??= {};
          currentSeries.style.marker.shape = shape;
        }
      }
      if (localName === "size" && currentSeries && hasAncestor(stack, "marker")) {
        currentSeries.style ??= {};
        currentSeries.style.marker ??= {};
        currentSeries.style.marker.size = parseFiniteNumber(
          plainAttribute(token, "val"),
          "A chart marker size",
          { minimum: 2, maximum: 72 },
        );
      }
      if (localName === "f") {
        const kind = hasAncestor(stack, "title") ? (currentAxis ? "axisTitle" : "title")
          : hasAncestor(stack, "bubbleSize") ? "bubbleSizes"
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
      if (localName === "overlay" && hasAncestor(stack, "title") && !currentAxis) {
        titleOverlay = parseBoolean(plainAttribute(token, "val"), false);
      }
      if (
        (localName === "catAx" || localName === "dateAx" || localName === "valAx")
        && isFrame(parent, "plotArea")
      ) {
        if (currentAxis) invalidFile("Chart axes cannot be nested.");
        currentAxis = {
          elementName: localName,
          axisType: localName === "catAx" ? "category" : localName === "dateAx" ? "date" : "value",
          deleted: false,
        };
      }
      if (localName === "axId" && currentGroup && isFrame(parent, currentGroup.localName)) {
        currentGroup.axisIds.push(parseAxisId(
          plainAttribute(token, "val"),
          "A chart-group axis identifier",
        ));
      }
      if (currentAxis && localName === "axId" && isFrame(parent, currentAxis.elementName)) {
        currentAxis.id = parseAxisId(
          plainAttribute(token, "val"),
          "A chart axis identifier",
        );
      }
      if (currentAxis && localName === "crossAx" && isFrame(parent, currentAxis.elementName)) {
        currentAxis.crossAxisId = parseAxisId(
          plainAttribute(token, "val"),
          "A chart crossing-axis identifier",
        );
      }
      if (currentAxis && localName === "delete") {
        currentAxis.deleted = parseBoolean(plainAttribute(token, "val"), false);
      }
      if (currentAxis && localName === "orientation" && hasAncestor(stack, "scaling")) {
        const orientation = plainAttribute(token, "val");
        if (orientation === "maxMin") currentAxis.reverse = true;
        else if (orientation === "minMax") currentAxis.reverse = false;
        else invalidFile("A chart axis orientation is invalid.");
      }
      if (currentAxis && localName === "logBase" && hasAncestor(stack, "scaling")) {
        currentAxis.logBase = parseFiniteNumber(plainAttribute(token, "val"), "A chart logarithm base", {
          minimum: 2,
          maximum: 1_000,
        });
        currentAxis.logarithmic = true;
      }
      if (currentAxis && localName === "min" && hasAncestor(stack, "scaling")) {
        currentAxis.minimum = parseFiniteNumber(plainAttribute(token, "val"), "A chart axis minimum");
      }
      if (currentAxis && localName === "max" && hasAncestor(stack, "scaling")) {
        currentAxis.maximum = parseFiniteNumber(plainAttribute(token, "val"), "A chart axis maximum");
      }
      if (currentAxis && localName === "axPos") {
        currentAxis.position = chartAxisPosition(plainAttribute(token, "val"));
        if (!currentAxis.position) invalidFile("A chart axis position is invalid.");
      }
      if (currentAxis && localName === "majorGridlines") currentAxis.majorGridlines = {};
      if (currentAxis && localName === "minorGridlines") currentAxis.minorGridlines = {};
      if (currentAxis && localName === "title" && isFrame(parent, currentAxis.elementName)) {
        currentAxis.title ??= {};
      }
      if (currentAxis && localName === "numFmt" && isFrame(parent, currentAxis.elementName)) {
        const formatCode = plainAttribute(token, "formatCode")?.trim();
        if (formatCode) currentAxis.numberFormat = formatCode;
      }
      if (currentAxis && localName === "majorUnit" && isFrame(parent, currentAxis.elementName)) {
        currentAxis.majorUnit = parseFiniteNumber(plainAttribute(token, "val"), "A chart major unit", {
          positive: true,
        });
      }
      if (currentAxis && localName === "minorUnit" && isFrame(parent, currentAxis.elementName)) {
        currentAxis.minorUnit = parseFiniteNumber(plainAttribute(token, "val"), "A chart minor unit", {
          positive: true,
        });
      }
      if (currentAxis && localName === "crosses" && isFrame(parent, currentAxis.elementName)) {
        const crosses = plainAttribute(token, "val");
        currentAxis.crossesAt = crosses === "max" ? "maximum"
          : crosses === "min" ? "minimum"
            : crosses === "autoZero" ? "zero" : undefined;
        if (currentAxis.crossesAt === undefined) invalidFile("A chart axis crossing is invalid.");
      }
      if (currentAxis && localName === "crossesAt" && isFrame(parent, currentAxis.elementName)) {
        currentAxis.crossesAt = parseFiniteNumber(
          plainAttribute(token, "val"),
          "A chart axis crossing value",
        );
      }
      if (localName === "plotVisOnly" && isFrame(parent, "chart")) {
        includeHiddenRows = !parseBoolean(plainAttribute(token, "val"), true);
      }
      if (localName === "dispBlanksAs" && isFrame(parent, "chart")) {
        const value = plainAttribute(token, "val");
        blankCellMode = value === "zero" ? "zero" : value === "span" ? "connect" : "gap";
      }
      if (
        localName === "dLbls"
        && currentGroup
        && hasAncestor(stack, currentGroup.localName)
      ) {
        dataLabelsSeen = true;
      }
      if (hasAncestor(stack, "dLbls")) {
        const value = plainAttribute(token, "val");
        if (localName === "showLegendKey") dataLabels.showLegendKey = parseBoolean(value, false);
        if (localName === "showVal") dataLabels.showValue = parseBoolean(value, false);
        if (localName === "showCatName") dataLabels.showCategoryName = parseBoolean(value, false);
        if (localName === "showSerName") dataLabels.showSeriesName = parseBoolean(value, false);
        if (localName === "showPercent") dataLabels.showPercentage = parseBoolean(value, false);
        if (localName === "showBubbleSize" && parseBoolean(value, false)) {
          warnings.add(
            "charts",
            "Bubble-size data labels are not represented and were disabled during import.",
            hostSheetName,
          );
        }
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
        if (localName === "numFmt") {
          const formatCode = plainAttribute(token, "formatCode")?.trim();
          if (formatCode) dataLabels.numberFormat = formatCode;
        }
        if (localName === "separator") textCapture = { text: "", target: "separator" };
      }
      if (localName === "spPr") {
        if (currentPoint) {
          currentPoint.style ??= {};
          activeShape = currentPoint.style;
        } else if (currentSeries && hasAncestor(stack, "marker")) {
          currentSeries.style ??= {};
          currentSeries.style.marker ??= {};
          activeShape = currentSeries.style.marker;
        } else if (currentSeries && hasAncestor(stack, "ser")) {
          currentSeries.style ??= {};
          activeShape = currentSeries.style;
        } else if (currentAxis && hasAncestor(stack, "majorGridlines")) {
          currentAxis.majorGridlines ??= {};
          activeShape = currentAxis.majorGridlines;
        } else if (currentAxis && hasAncestor(stack, "minorGridlines")) {
          currentAxis.minorGridlines ??= {};
          activeShape = currentAxis.minorGridlines;
        } else if (isFrame(parent, "plotArea")) {
          plotAreaStyle ??= {};
          activeShape = plotAreaStyle;
        } else if (isFrame(parent, "chartSpace")) {
          chartAreaStyle ??= {};
          activeShape = chartAreaStyle;
        } else {
          warnings.add("charts", "An unsupported chart shape style was normalized.", hostSheetName);
        }
      }
      if (
        localName === "txPr"
        && !hasAncestor(stack, "legend")
        && !hasAncestor(stack, "dLbls")
        && !hasAncestor(stack, "title")
        && !currentAxis
      ) {
        warnings.add("charts", "An unsupported default chart text style was normalized.", hostSheetName);
      }
      if (localName === "extLst") {
        warnings.add("charts", "Extended chart metadata was not retained.", hostSheetName);
      }
    }
    if (
      token.name.namespaceUri === DRAWING_NAMESPACE
      && token.name.localName === "t"
      && hasAncestor(stack, "title")
    ) textCapture = { text: "", target: currentAxis ? "axisTitle" : "title" };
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
    if (token.name.namespaceUri === DRAWING_NAMESPACE) {
      const localName = token.name.localName;
      if (localName === "rPr" || localName === "defRPr") {
        if (currentAxis && hasAncestor(stack, "title")) {
          currentAxis.title ??= {};
          currentAxis.title.style ??= {};
          activeTextStyle = currentAxis.title.style;
        } else if (hasAncestor(stack, "title")) {
          titleStyle ??= {};
          activeTextStyle = titleStyle;
        } else if (hasAncestor(stack, "legend")) {
          legendStyle ??= {};
          activeTextStyle = legendStyle;
        } else if (hasAncestor(stack, "dLbls")) {
          dataLabels.style ??= {};
          activeTextStyle = dataLabels.style;
        }
        if (activeTextStyle) {
          const bold = plainAttribute(token, "b");
          const italic = plainAttribute(token, "i");
          const size = plainAttribute(token, "sz");
          if (bold !== undefined) activeTextStyle.bold = parseBoolean(bold, false);
          if (italic !== undefined) activeTextStyle.italic = parseBoolean(italic, false);
          if (size !== undefined) {
            activeTextStyle.fontSize = parseFiniteNumber(size, "A chart font size", {
              positive: true,
            }) / 100;
          }
        }
      }
      if (localName === "latin" && activeTextStyle) {
        const typeface = plainAttribute(token, "typeface")?.trim();
        if (typeface) activeTextStyle.fontFamily = typeface;
      }
      if (
        localName === "bodyPr"
        && currentAxis
        && !hasAncestor(stack, "title")
      ) {
        const rotation = plainAttribute(token, "rot");
        if (rotation !== undefined) {
          currentAxis.labelRotation = parseFiniteNumber(
            rotation,
            "A chart axis label rotation",
            { minimum: -5_400_000, maximum: 5_400_000 },
          ) / 60_000;
        }
      }
      if (localName === "ln" && activeShape) {
        activeShape.line ??= {};
        const width = plainAttribute(token, "w");
        if (width !== undefined) {
          activeShape.line.width = parseFiniteNumber(width, "A chart line width", {
            minimum: 0,
          }) / 12_700;
        }
      }
      if (localName === "solidFill") {
        activeColorTarget = chartFillTarget(activeShape, activeTextStyle, stack) ?? null;
      }
      if (localName === "gradFill") {
        if (activeGradientFill || activePatternFill) invalidFile("Chart fills cannot be nested.");
        const target = chartFillTarget(activeShape, activeTextStyle, stack);
        if (target) {
          activeGradientFill = { target, stops: [], currentStop: null };
        } else {
          warnings.add("charts", "A chart gradient fill was normalized.", hostSheetName);
        }
      }
      if (localName === "gs" && activeGradientFill && isFrame(parent, "gsLst", DRAWING_NAMESPACE)) {
        const position = parseFiniteNumber(
          plainAttribute(token, "pos"),
          "A chart gradient-stop position",
          { minimum: 0, maximum: 100_000 },
        );
        if (!Number.isInteger(position)) invalidFile("A chart gradient-stop position is invalid.");
        if (activeGradientFill.stops.length >= MAX_CHART_GRADIENT_STOPS) {
          throw new XlsxWorkbookFormatError("file-too-large", "A chart gradient contains too many stops.");
        }
        const stop: MutableGradientStop = { fill: {}, position };
        activeGradientFill.stops.push(stop);
        activeGradientFill.currentStop = stop;
        activeColorTarget = { fill: stop.fill };
      }
      if (localName === "pattFill") {
        if (activeGradientFill || activePatternFill) invalidFile("Chart fills cannot be nested.");
        const target = chartFillTarget(activeShape, activeTextStyle, stack);
        if (target) {
          activePatternFill = {
            target,
            foreground: {},
            background: {},
            ...(plainAttribute(token, "prst") ? { preset: plainAttribute(token, "prst") } : {}),
          };
        } else {
          warnings.add("charts", "A chart pattern fill was normalized.", hostSheetName);
        }
      }
      if (activePatternFill && localName === "fgClr" && isFrame(parent, "pattFill", DRAWING_NAMESPACE)) {
        activeColorTarget = { fill: activePatternFill.foreground };
      }
      if (activePatternFill && localName === "bgClr" && isFrame(parent, "pattFill", DRAWING_NAMESPACE)) {
        activeColorTarget = { fill: activePatternFill.background };
      }
      if (localName === "srgbClr" && activeColorTarget) {
        const color = parseSrgbColor(plainAttribute(token, "val"));
        setActiveChartColor(activeColorTarget, color);
      }
      if (localName === "schemeClr" && activeColorTarget) {
        const color = resolveChartSchemeColor(plainAttribute(token, "val"), theme);
        if (color) {
          setActiveChartColor(activeColorTarget, color);
          warnings.add(
            "charts",
            "A theme-linked chart color was imported as concrete RGB.",
            hostSheetName,
          );
        } else {
          warnings.add(
            "charts",
            "A theme-linked chart color could not be resolved and uses the supported model default.",
            hostSheetName,
          );
        }
      }
      if (localName === "sysClr" && activeColorTarget) {
        const color = resolveChartSystemColor(token);
        if (color) {
          setActiveChartColor(activeColorTarget, color);
          warnings.add(
            "charts",
            "A system-linked chart color was imported as concrete RGB.",
            hostSheetName,
          );
        } else {
          warnings.add(
            "charts",
            "A system-linked chart color could not be resolved and uses the supported model default.",
            hostSheetName,
          );
        }
      }
      if (localName === "prstClr" && activeColorTarget) {
        const color = resolveChartPresetColor(plainAttribute(token, "val"));
        if (color) {
          setActiveChartColor(activeColorTarget, color);
          warnings.add(
            "charts",
            "A preset chart color was imported as concrete RGB.",
            hostSheetName,
          );
        } else {
          warnings.add(
            "charts",
            "An unsupported preset chart color uses the supported model default.",
            hostSheetName,
          );
        }
      }
      if (
        (localName === "tint" || localName === "shade")
        && activeColorTarget
        && (
          isFrame(parent, "schemeClr", DRAWING_NAMESPACE)
          || isFrame(parent, "srgbClr", DRAWING_NAMESPACE)
          || isFrame(parent, "sysClr", DRAWING_NAMESPACE)
          || isFrame(parent, "prstClr", DRAWING_NAMESPACE)
        )
      ) {
        const color = activeChartColor(activeColorTarget);
        const amount = parseFiniteNumber(
          plainAttribute(token, "val"),
          `A chart color ${localName}`,
          { minimum: 0, maximum: 100_000 },
        );
        if (color) setActiveChartColor(activeColorTarget, applyDrawingMlTintOrShade(color, localName, amount));
      }
      if (
        (localName === "lumMod" || localName === "lumOff")
        && activeColorTarget
        && (
          isFrame(parent, "schemeClr", DRAWING_NAMESPACE)
          || isFrame(parent, "srgbClr", DRAWING_NAMESPACE)
          || isFrame(parent, "sysClr", DRAWING_NAMESPACE)
          || isFrame(parent, "prstClr", DRAWING_NAMESPACE)
        )
      ) {
        const color = activeChartColor(activeColorTarget);
        const amount = parseDrawingMlPercentage(
          plainAttribute(token, "val"),
          `A chart color ${localName}`,
        );
        if (color) {
          setActiveChartColor(
            activeColorTarget,
            applyDrawingMlLuminanceTransform(color, localName, amount),
          );
        }
      }
      if (localName === "alpha" && activeColorTarget?.fill) {
        const opacity = parseFiniteNumber(plainAttribute(token, "val"), "A chart color alpha", {
          minimum: 0,
          maximum: 100_000,
        });
        activeColorTarget.fill.transparency = Math.round(
          (1 - opacity / 100_000) * 100_000,
        ) / 100_000;
      }
      if (localName === "prstDash" && activeShape?.line) {
        const dash = parseDash(plainAttribute(token, "val"));
        if (dash) activeShape.line.dash = dash;
        else warnings.add("charts", "An unsupported chart line dash was normalized.", hostSheetName);
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen || !chartSeen) invalidFile("A chart part is incomplete.");
  const pivotSource = pivotSourceSeen
    ? parsePivotChartSource(
        pivotSourceName,
        pivotSourceFormatId ?? invalidFile("A PivotChart source is missing its format identifier."),
        sheetNames,
      )
    : undefined;
  if (groups.length === 0) {
    warnings.add("charts", "An empty chart was not imported.", hostSheetName);
    return undefined;
  }
  const groupTypes = groups.map((group) => chartTypeFromGroup(
    group.localName,
    group.barDirection,
  ));
  const type = inferComboBaseType(groupTypes);
  if (!type || !CHART_TYPES.has(type) || seriesSequence === 0) {
    warnings.add("charts", "An unsupported or empty chart was not imported.", hostSheetName);
    return undefined;
  }
  if (groupTypes.some((groupType) => !comboTypeIsCompatible(type, groupType))) {
    warnings.add("charts", "An incompatible chart combination was not imported.", hostSheetName);
    return undefined;
  }

  const allAxes = [...categoryAxes, ...valueAxes];
  const axesById = new Map<number, MutableAxis>();
  for (const axis of allAxes) {
    if (axis.id === undefined || axis.crossAxisId === undefined) {
      invalidFile("A chart axis is missing its identifier or crossing axis.");
    }
    if (axesById.has(axis.id)) invalidFile("A chart contains duplicate axis identifiers.");
    axesById.set(axis.id, axis);
  }
  const axialGroups = groups.filter((_, index) => isAxialChartType(groupTypes[index]!));
  for (const group of groups) {
    const groupType = chartTypeFromGroup(group.localName, group.barDirection);
    if (isAxialChartType(groupType)) {
      if (group.axisIds.length !== 2 || group.axisIds[0] === group.axisIds[1]) {
        invalidFile("A chart group must reference two distinct axes.");
      }
      for (const axisId of group.axisIds) {
        if (!axesById.has(axisId)) invalidFile("A chart group references a missing axis.");
      }
    } else if (group.axisIds.length > 0) {
      invalidFile("A circular chart group cannot reference axes.");
    }
  }
  const primaryGroup = isNumericXYChartType(type)
    ? axialGroups[0]
    : axialGroups.find((group) => (
        !isNumericXYChartType(chartTypeFromGroup(group.localName, group.barDirection))
      ));
  const primaryPairKey = primaryGroup ? axisPairKey(primaryGroup.axisIds) : undefined;
  const pairKeys = new Set(axialGroups.map((group) => axisPairKey(group.axisIds)));
  if (pairKeys.size > 2) {
    warnings.add("charts", "A chart using more than two axis groups was not imported.", hostSheetName);
    return undefined;
  }
  const resolvedGroups: ResolvedChartGroup[] = groups.map((group, index) => {
    const groupType = groupTypes[index]!;
    return {
      group,
      type: groupType,
      axisGroup: isAxialChartType(groupType)
        && primaryPairKey !== undefined
        && axisPairKey(group.axisIds) !== primaryPairKey
        ? "secondary"
        : "primary",
    };
  });
  for (const resolved of resolvedGroups) {
    if (!isAxialChartType(resolved.type)) continue;
    if (resolved.type === "scatter" && type !== "scatter" && resolved.axisGroup !== "secondary") {
      warnings.add(
        "charts",
        "A scatter overlay that does not use secondary axes was not imported.",
        hostSheetName,
      );
      return undefined;
    }
    const firstAxis = axesById.get(resolved.group.axisIds[0]!)!;
    const secondAxis = axesById.get(resolved.group.axisIds[1]!)!;
    if (
      (isNumericXYChartType(resolved.type)
        && (firstAxis.elementName !== "valAx" || secondAxis.elementName !== "valAx"))
      || (!isNumericXYChartType(resolved.type)
        && (
          (firstAxis.elementName !== "catAx" && firstAxis.elementName !== "dateAx")
          || secondAxis.elementName !== "valAx"
        ))
    ) {
      warnings.add("charts", "A chart group uses incompatible axis types.", hostSheetName);
      return undefined;
    }
    if (
      firstAxis.crossAxisId !== secondAxis.id
      || secondAxis.crossAxisId !== firstAxis.id
    ) invalidFile("A chart axis pair has inconsistent crossing references.");
  }

  const series = resolvedGroups.flatMap((resolved) => (
    resolved.group.series.map((entry) => ({
      entry,
      record: {
        ...entry.record,
        ...(resolved.axisGroup === "secondary" ? { axisGroup: "secondary" as const } : {}),
        ...(resolved.type !== type ? { chartType: resolved.type } : {}),
      } satisfies XlsxCoreChartSeriesRecord,
    }))
  )).sort((left, right) => (
    (left.entry.order ?? left.entry.index ?? left.entry.sequence)
    - (right.entry.order ?? right.entry.index ?? right.entry.sequence)
    || left.entry.sequence - right.entry.sequence
  )).map((item) => item.record);
  const categoricalSeries = series.filter((item) => (
    !isNumericXYChartType(item.chartType ?? type)
  ));
  const sharedCategory = categoricalSeries[0]?.categorySource;
  if (categoricalSeries.some((item) => !rangeEquals(item.categorySource, sharedCategory))) {
    warnings.add("charts", "A chart with per-series category ranges was not imported.", hostSheetName);
    return undefined;
  }
  const source = deriveChartSource(series);
  if (!source && !pivotSource && type !== "bubble") {
    warnings.add(
      "charts",
      "A chart whose series span multiple worksheets was not imported by this chart slice.",
      hostSheetName,
    );
    return undefined;
  }
  const primaryResolvedGroup = resolvedGroups.find((group) => (
    group.axisGroup === "primary" && isAxialChartType(group.type)
  ));
  const secondaryResolvedGroup = resolvedGroups.find((group) => (
    group.axisGroup === "secondary" && isAxialChartType(group.type)
  ));
  const primaryCategoryAxis = primaryResolvedGroup
    ? axesById.get(primaryResolvedGroup.group.axisIds[0]!)
    : undefined;
  const primaryValueAxis = primaryResolvedGroup
    ? axesById.get(primaryResolvedGroup.group.axisIds[1]!)
    : undefined;
  const secondaryCategoryAxis = secondaryResolvedGroup
    ? axesById.get(secondaryResolvedGroup.group.axisIds[0]!)
    : undefined;
  const secondaryValueAxis = secondaryResolvedGroup
    ? axesById.get(secondaryResolvedGroup.group.axisIds[1]!)
    : undefined;
  const primaryCategoryAxisRecord = primaryCategoryAxis
    ? finishAxis(primaryCategoryAxis, type === "bar" ? "left" : "bottom")
    : undefined;
  const primaryValueAxisRecord = primaryValueAxis
    ? finishAxis(primaryValueAxis, type === "bar" ? "bottom" : "left")
    : undefined;
  const secondaryCategoryAxisRecord = secondaryCategoryAxis
    ? finishAxis(
        secondaryCategoryAxis,
        type === "bar" ? "right" : "top",
        "maximum",
      )
    : undefined;
  const secondaryValueAxisRecord = secondaryValueAxis
    ? finishAxis(
        secondaryValueAxis,
        type === "bar" ? "top" : "right",
        "maximum",
      )
    : undefined;
  showGridlines = !!primaryValueAxis?.majorGridlines;
  return {
    name,
    zIndex,
    anchor,
    type,
    ...(source ? { source } : {}),
    ...(pivotSource ? { pivotSource } : {}),
    series,
    ...(title.trim() ? { title: title.trim() } : {}),
    ...(titleSource ? { titleSource } : {}),
    ...(titleOverlay ? { titleOverlay: true } : {}),
    ...(hasProperties(titleStyle) ? { titleStyle } : {}),
    showTitle: titleSeen && !autoTitleDeleted,
    showLegend,
    ...(legendPosition ? { legendPosition } : {}),
    ...(legendOverlay !== undefined ? { legendOverlay } : {}),
    ...(hasProperties(legendStyle) ? { legendStyle } : {}),
    showCategoryAxis: !!primaryCategoryAxis && !primaryCategoryAxis.deleted,
    showValueAxis: !!primaryValueAxis && !primaryValueAxis.deleted,
    showGridlines,
    ...(dataLabelsSeen ? { dataLabels } : {}),
    ...(
      primaryCategoryAxisRecord
      || primaryValueAxisRecord
      || secondaryCategoryAxisRecord
      || secondaryValueAxisRecord
      ? {
          axes: {
            ...(primaryCategoryAxisRecord ? { primaryCategory: primaryCategoryAxisRecord } : {}),
            ...(primaryValueAxisRecord ? { primaryValue: primaryValueAxisRecord } : {}),
            ...(secondaryCategoryAxisRecord
              ? { secondaryCategory: secondaryCategoryAxisRecord }
              : {}),
            ...(secondaryValueAxisRecord ? { secondaryValue: secondaryValueAxisRecord } : {}),
          },
        }
      : {}),
    ...(categoryStyles.length > 0 ? { categoryStyles } : {}),
    ...(hasProperties(chartAreaStyle) ? { chartAreaStyle } : {}),
    ...(hasProperties(plotAreaStyle) ? { plotAreaStyle } : {}),
    ...(blankCellMode ? { blankCellMode } : {}),
    includeHiddenRows,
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

function drawingValueNode(localName: string, value: string | number): XmlElementNode {
  return a(localName, [attr("val", String(value))]);
}

function chartColor(value: string, label: string): string {
  if (!/^#[0-9a-f]{6}$/i.test(value)) invalidFile(`${label} is invalid.`);
  return value.slice(1).toUpperCase();
}

function writeSolidFill(style: XlsxCoreChartFillStyleRecord): XmlElementNode | undefined {
  if (!style.color) return undefined;
  const transparency = style.transparency ?? 0;
  if (!Number.isFinite(transparency) || transparency < 0 || transparency > 1) {
    invalidFile("A chart fill transparency is invalid.");
  }
  return a("solidFill", [], [
    a("srgbClr", [attr("val", chartColor(style.color, "A chart fill color"))], [
      ...(transparency > 0
        ? [drawingValueNode("alpha", Math.round((1 - transparency) * 100_000))]
        : []),
    ]),
  ]);
}

function writeOutline(style: XlsxCoreChartLineStyleRecord): XmlElementNode {
  const width = style.width;
  if (width !== undefined && (!Number.isFinite(width) || width < 0)) {
    invalidFile("A chart line width is invalid.");
  }
  const dash = style.dash === "dash" ? "dash"
    : style.dash === "dot" ? "sysDot"
      : style.dash === "dashDot" ? "dashDot"
        : style.dash === "longDash" ? "lgDash" : "solid";
  const fill = writeSolidFill(style);
  return a("ln", [
    ...(width !== undefined ? [attr("w", String(Math.round(width * 12_700)))] : []),
  ], [
    ...(fill ? [fill] : []),
    ...(style.dash ? [a("prstDash", [attr("val", dash)])] : []),
  ]);
}

function writeShapeProperties(
  style: XlsxCoreChartAreaStyleRecord | XlsxCoreChartSeriesStyleRecord | undefined,
  options: { fallbackColorTarget?: "fill" | "line" } = {},
): XmlElementNode | undefined {
  if (!style) return undefined;
  const fallbackColor = "color" in style ? style.color : undefined;
  const fill = style.fill
    ? fallbackColor && options.fallbackColorTarget === "fill" && !style.fill.color
      ? { ...style.fill, color: fallbackColor }
      : style.fill
    : fallbackColor && options.fallbackColorTarget === "fill"
      ? { color: fallbackColor }
      : undefined;
  const line = style.line
    ? fallbackColor && options.fallbackColorTarget === "line" && !style.line.color
      ? { ...style.line, color: fallbackColor }
      : style.line
    : fallbackColor && options.fallbackColorTarget === "line"
      ? { color: fallbackColor }
      : undefined;
  const fillNode = fill ? writeSolidFill(fill) : undefined;
  if (!fillNode && !line) return undefined;
  return c("spPr", [], [
    ...(fillNode ? [fillNode] : []),
    ...(line ? [writeOutline(line)] : []),
  ]);
}

function textStyleAttributes(style: XlsxCoreChartTextStyleRecord | undefined): XmlWriteAttribute[] {
  if (!style) return [];
  if (style.fontSize !== undefined && (!Number.isFinite(style.fontSize) || style.fontSize <= 0)) {
    invalidFile("A chart font size is invalid.");
  }
  return [
    ...(style.bold !== undefined ? [attr("b", style.bold ? "1" : "0")] : []),
    ...(style.italic !== undefined ? [attr("i", style.italic ? "1" : "0")] : []),
    ...(style.fontSize !== undefined ? [attr("sz", String(Math.round(style.fontSize * 100)))] : []),
  ];
}

function textStyleChildren(style: XlsxCoreChartTextStyleRecord | undefined): XmlElementNode[] {
  if (!style) return [];
  return [
    ...(style.color
      ? [a("solidFill", [], [a("srgbClr", [attr("val", chartColor(style.color, "A chart text color"))])])]
      : []),
    ...(style.fontFamily ? [a("latin", [attr("typeface", style.fontFamily)])] : []),
  ];
}

function writeTextProperties(
  style: XlsxCoreChartTextStyleRecord | undefined,
  labelRotation?: number,
): XmlElementNode | undefined {
  if (!style && labelRotation === undefined) return undefined;
  if (
    labelRotation !== undefined
    && (!Number.isFinite(labelRotation) || labelRotation < -90 || labelRotation > 90)
  ) invalidFile("A chart axis label rotation is invalid.");
  return c("txPr", [], [
    a("bodyPr", [
      ...(labelRotation !== undefined
        ? [attr("rot", String(Math.round(labelRotation * 60_000)))]
        : []),
    ]),
    a("lstStyle"),
    a("p", [], [
      a("pPr", [], [a("defRPr", textStyleAttributes(style), textStyleChildren(style))]),
      a("endParaRPr", [attr("lang", "en-US")]),
    ]),
  ]);
}

function quoteSheetName(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

function pivotSourceName(
  source: NonNullable<XlsxCoreChartRecord["pivotSource"]>,
  sheetNames: readonly string[],
): string {
  if (
    !source.pivotTableName.trim()
    || source.pivotTableName !== source.pivotTableName.trim()
    || source.pivotTableName.includes("!")
  ) {
    invalidFile("A PivotChart has an invalid PivotTable name.");
  }
  if (
    !Number.isInteger(source.formatId)
    || source.formatId < 0
    || source.formatId > 4_294_967_295
  ) invalidFile("A PivotChart has an invalid format identifier.");
  if (source.sheetIndex === undefined) return source.pivotTableName;
  const sheetName = sheetNames[source.sheetIndex];
  if (!sheetName) invalidFile("A PivotChart references a missing worksheet.");
  const workbookQualifiedSheet = `[0]${sheetName}`;
  const qualifiedSheet = /^[A-Za-z0-9_.]+$/.test(sheetName)
    ? workbookQualifiedSheet
    : `'${workbookQualifiedSheet.replace(/'/g, "''")}'`;
  return `${qualifiedSheet}!${source.pivotTableName}`;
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

function chartCellKey(row: number, col: number): string {
  return `${row},${col}`;
}

function createChartWriteContext(workbook: XlsxCoreWorkbookRecord): ChartWriteContext {
  return {
    workbook,
    sheetNames: workbook.sheets.map((sheet) => sheet.name),
    cellsBySheet: workbook.sheets.map((sheet) => new Map(
      sheet.cells.map((cell) => [chartCellKey(cell.row, cell.col), cell] as const),
    )),
  };
}

function chartCachePointCount(reference: XlsxCoreChartRangeReferenceRecord): number {
  const rows = reference.range.end.row - reference.range.start.row + 1;
  const columns = reference.range.end.col - reference.range.start.col + 1;
  const count = rows * columns;
  if (
    !Number.isSafeInteger(count)
    || rows <= 0
    || columns <= 0
    || count > MAX_CHART_CACHE_POINTS
  ) {
    throw new XlsxWorkbookFormatError("file-too-large", "A chart source contains too many cache points.");
  }
  return count;
}

function numericChartCacheValue(
  value: XlsxCoreCellValue | undefined,
  dateSystem: XlsxCoreWorkbookRecord["dateSystem"],
): number | undefined {
  if (!value) return undefined;
  if (value.kind === "number") {
    if (!Number.isFinite(value.value)) invalidFile("A numeric chart source cell is not finite.");
    return value.value;
  }
  if (value.kind === "boolean") return value.value ? 1 : 0;
  if (value.kind !== "date") return undefined;
  const timestamp = Date.parse(value.value);
  if (!Number.isFinite(timestamp)) invalidFile("A chart source date is invalid.");
  if (dateSystem === "1904") {
    return (timestamp - EXCEL_1904_EPOCH_MILLISECONDS) / DAY_MILLISECONDS;
  }
  const serial = (timestamp - EXCEL_1900_EPOCH_MILLISECONDS) / DAY_MILLISECONDS;
  return serial >= 60 ? serial + 1 : serial;
}

function stringChartCacheValue(value: XlsxCoreCellValue | undefined): string | undefined {
  if (!value) return undefined;
  if (value.kind === "string" || value.kind === "error" || value.kind === "date") return value.value;
  if (value.kind === "number") {
    if (!Number.isFinite(value.value)) invalidFile("A numeric chart source cell is not finite.");
    return String(value.value);
  }
  return value.value ? "TRUE" : "FALSE";
}

function writeChartCache(
  kind: "strRef" | "numRef",
  reference: XlsxCoreChartRangeReferenceRecord,
  context: ChartWriteContext,
): XmlElementNode {
  const sheet = context.workbook.sheets[reference.sheetIndex];
  const cells = context.cellsBySheet[reference.sheetIndex];
  if (!sheet || !cells) invalidFile("A chart references a missing worksheet.");
  const pointCount = chartCachePointCount(reference);
  const points: XmlElementNode[] = [];
  let formatCode: string | undefined;
  let index = 0;
  for (let row = reference.range.start.row; row <= reference.range.end.row; row += 1) {
    for (let col = reference.range.start.col; col <= reference.range.end.col; col += 1) {
      const cell = cells.get(chartCellKey(row, col));
      if (cell) {
        const styleIndex = cell.styleIndex ?? 0;
        const style = context.workbook.styles[styleIndex];
        if (!style) invalidFile("A chart source cell references a missing cell style.");
        formatCode ??= style.numberFormat;
      }
      const value = kind === "numRef"
        ? numericChartCacheValue(cell?.value, context.workbook.dateSystem)
        : stringChartCacheValue(cell?.value);
      if (value !== undefined) {
        points.push(c("pt", [attr("idx", String(index))], [
          c("v", [], [{ type: "text", value: String(value) }]),
        ]));
      }
      index += 1;
    }
  }
  return c(kind === "strRef" ? "strCache" : "numCache", [], [
    ...(kind === "numRef" ? [c("formatCode", [], [{ type: "text", value: formatCode ?? "General" }])] : []),
    valueNode("ptCount", pointCount),
    ...points,
  ]);
}

function rangeForCell(
  reference: XlsxCoreChartCellReferenceRecord,
): XlsxCoreChartRangeReferenceRecord {
  return {
    sheetIndex: reference.sheetIndex,
    range: {
      start: { row: reference.row, col: reference.col },
      end: { row: reference.row, col: reference.col },
    },
  };
}

function categoryReferenceKind(
  reference: XlsxCoreChartRangeReferenceRecord,
  context: ChartWriteContext,
): "strRef" | "numRef" {
  chartCachePointCount(reference);
  const cells = context.cellsBySheet[reference.sheetIndex];
  if (!cells) invalidFile("A chart references a missing worksheet.");
  let hasNumericValue = false;
  for (let row = reference.range.start.row; row <= reference.range.end.row; row += 1) {
    for (let col = reference.range.start.col; col <= reference.range.end.col; col += 1) {
      const value = cells.get(chartCellKey(row, col))?.value;
      if (!value || value.kind === "error") continue;
      if (value.kind === "string") return "strRef";
      hasNumericValue = true;
    }
  }
  return hasNumericValue ? "numRef" : "strRef";
}

function formulaReference(
  kind: "strRef" | "numRef",
  formula: string,
  reference: XlsxCoreChartRangeReferenceRecord,
  context: ChartWriteContext,
): XmlElementNode {
  return c(kind, [], [
    c("f", [], [{ type: "text", value: formula }]),
    writeChartCache(kind, reference, context),
  ]);
}

function markerSymbol(shape: XlsxCoreChartMarkerStyleRecord["shape"]): string {
  return shape === "automatic" || shape === undefined ? "auto" : shape;
}

function writeMarker(
  style: XlsxCoreChartMarkerStyleRecord | undefined,
  fallbackColor?: string,
): XmlElementNode {
  const shapeStyle: XlsxCoreChartSeriesStyleRecord | undefined = style
    ? {
        fill: style.fill && fallbackColor && !style.fill.color
          ? { ...style.fill, color: fallbackColor }
          : style.fill,
        line: style.line && fallbackColor && !style.line.color
          ? { ...style.line, color: fallbackColor }
          : style.line,
      }
    : undefined;
  const shape = writeShapeProperties(shapeStyle);
  return c("marker", [], [
    valueNode("symbol", markerSymbol(style?.shape)),
    ...(style?.size !== undefined ? [valueNode("size", style.size)] : []),
    ...(shape ? [shape] : []),
  ]);
}

function materializeSeriesComponentColors(
  style: XlsxCoreChartSeriesStyleRecord | undefined,
): XlsxCoreChartSeriesStyleRecord | undefined {
  const color = style?.color;
  if (!style || !color) return style;
  const marker = style.marker
    ? {
        ...style.marker,
        ...(style.marker.fill && !style.marker.fill.color
          ? { fill: { ...style.marker.fill, color } }
          : {}),
        ...(style.marker.line && !style.marker.line.color
          ? { line: { ...style.marker.line, color } }
          : {}),
      }
    : undefined;
  return {
    ...style,
    ...(style.fill && !style.fill.color ? { fill: { ...style.fill, color } } : {}),
    ...(style.line && !style.line.color ? { line: { ...style.line, color } } : {}),
    ...(marker ? { marker } : {}),
  };
}

function writeDataPoints(
  styles: readonly XlsxCoreChartSeriesStyleRecord[] | undefined,
): XmlElementNode[] {
  return (styles ?? []).flatMap((style, index) => {
    const shape = writeShapeProperties(style, { fallbackColorTarget: "fill" });
    return shape ? [c("dPt", [], [valueNode("idx", index), shape])] : [];
  });
}

function writeSeries(
  series: XlsxCoreChartSeriesRecord,
  index: number,
  type: XlsxCoreChartType,
  context: ChartWriteContext,
  categoryStyles: readonly XlsxCoreChartSeriesStyleRecord[] | undefined,
): XmlElementNode {
  const children: XmlWriteNode[] = [valueNode("idx", index), valueNode("order", index)];
  const style = materializeSeriesComponentColors(series.style);
  if (series.nameSource) {
    children.push(c("tx", [], [formulaReference(
      "strRef",
      cellFormula(series.nameSource, context.sheetNames),
      rangeForCell(series.nameSource),
      context,
    )]));
  } else if (series.name) {
    children.push(c("tx", [], [c("v", [], [{ type: "text", value: series.name }])]));
  }
  const shape = writeShapeProperties(style, {
    fallbackColorTarget: type === "line" || type === "scatter" ? "line" : "fill",
  });
  if (shape) children.push(shape);
  if (type === "line" || type === "scatter") {
    children.push(writeMarker(style?.marker, style?.color));
  }
  children.push(...writeDataPoints(categoryStyles));
  if (isNumericXYChartType(type)) {
    if (!series.xValuesSource) invalidFile(`A ${type} chart series is missing its x-values formula.`);
    children.push(
      c("xVal", [], [formulaReference(
        "numRef",
        referenceFormula(series.xValuesSource, context.sheetNames),
        series.xValuesSource,
        context,
      )]),
      c("yVal", [], [formulaReference(
        "numRef",
        referenceFormula(series.valuesSource, context.sheetNames),
        series.valuesSource,
        context,
      )]),
    );
    if (type === "bubble") {
      if (!series.bubbleSizeSource) {
        invalidFile("A bubble chart series is missing its bubble-size formula.");
      }
      children.push(c("bubbleSize", [], [formulaReference(
        "numRef",
        referenceFormula(series.bubbleSizeSource, context.sheetNames),
        series.bubbleSizeSource,
        context,
      )]));
      children.push(valueNode("bubble3D", false));
    }
  } else {
    if (series.categorySource) {
      const categoryKind = categoryReferenceKind(series.categorySource, context);
      children.push(c("cat", [], [formulaReference(
        categoryKind,
        referenceFormula(series.categorySource, context.sheetNames),
        series.categorySource,
        context,
      )]));
    }
    children.push(c("val", [], [formulaReference(
      "numRef",
      referenceFormula(series.valuesSource, context.sheetNames),
      series.valuesSource,
      context,
    )]));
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
  const textProperties = writeTextProperties(dataLabels.style);
  return c("dLbls", [], [
    ...(dataLabels.numberFormat
      ? [c("numFmt", [
          attr("formatCode", dataLabels.numberFormat),
          attr("sourceLinked", "0"),
        ])]
      : []),
    ...(textProperties ? [textProperties] : []),
    ...(position ? [valueNode("dLblPos", position)] : []),
    valueNode("showLegendKey", dataLabels.showLegendKey ?? false),
    valueNode("showVal", dataLabels.showValue ?? false),
    valueNode("showCatName", dataLabels.showCategoryName ?? false),
    valueNode("showSerName", dataLabels.showSeriesName ?? false),
    valueNode("showPercent", dataLabels.showPercentage ?? false),
    valueNode("showBubbleSize", false),
    ...(dataLabels.separator !== undefined
      ? [c("separator", [], [{ type: "text", value: dataLabels.separator }])]
      : []),
  ]);
}

interface ChartWriteSeriesEntry {
  readonly index: number;
  readonly series: XlsxCoreChartSeriesRecord;
}

interface ChartWriteGroup {
  readonly axisGroup: "primary" | "secondary";
  readonly type: XlsxCoreChartType;
  readonly series: ChartWriteSeriesEntry[];
}

function writeChartGroup(
  chart: XlsxCoreChartRecord,
  group: ChartWriteGroup,
  context: ChartWriteContext,
  axisIds: readonly [number, number] | undefined,
): XmlElementNode {
  const series = group.series.map((entry) => writeSeries(
    entry.series,
    entry.index,
    group.type,
    context,
    entry.index === 0 || group.type === "doughnut"
      ? chart.categoryStyles
      : undefined,
  ));
  const labels = chart.dataLabels ? [writeDataLabels(chart.dataLabels)] : [];
  const axes = axisIds
    ? [valueNode("axId", axisIds[0]), valueNode("axId", axisIds[1])]
    : [];
  if (group.type === "column" || group.type === "bar") {
    return c("barChart", [], [
      valueNode("barDir", group.type === "bar" ? "bar" : "col"),
      valueNode("grouping", "clustered"),
      valueNode("varyColors", false),
      ...series,
      ...labels,
      valueNode("gapWidth", 150),
      valueNode("overlap", 0),
      ...axes,
    ]);
  }
  if (group.type === "line") {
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
  if (group.type === "area") {
    return c("areaChart", [], [
      valueNode("grouping", "standard"),
      valueNode("varyColors", false),
      ...series,
      ...labels,
      ...axes,
    ]);
  }
  if (group.type === "pie") {
    return c("pieChart", [], [valueNode("varyColors", true), ...series, ...labels, valueNode("firstSliceAng", 0)]);
  }
  if (group.type === "doughnut") {
    return c("doughnutChart", [], [
      valueNode("varyColors", true),
      ...series,
      ...labels,
      valueNode("firstSliceAng", 0),
      valueNode("holeSize", 50),
    ]);
  }
  if (group.type === "bubble") {
    return c("bubbleChart", [], [
      valueNode("varyColors", false),
      ...series,
      ...labels,
      valueNode("bubble3D", false),
      valueNode("bubbleScale", 100),
      valueNode("showNegBubbles", false),
      valueNode("sizeRepresents", "area"),
      ...axes,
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

function writeScaling(axis: XlsxCoreChartAxisRecord | undefined): XmlElementNode {
  return c("scaling", [], [
    ...(axis?.logarithmic ? [valueNode("logBase", axis.logBase ?? 10)] : []),
    valueNode("orientation", axis?.reverse ? "maxMin" : "minMax"),
    ...(axis?.maximum !== undefined ? [valueNode("max", axis.maximum)] : []),
    ...(axis?.minimum !== undefined ? [valueNode("min", axis.minimum)] : []),
  ]);
}

function writeGridlines(
  localName: "majorGridlines" | "minorGridlines",
  style: XlsxCoreChartAxisRecord["majorGridlines"],
): XmlElementNode {
  const shape = style?.line
    ? writeShapeProperties({ line: style.line })
    : undefined;
  return c(localName, [], shape ? [shape] : []);
}

function writeCrossing(
  axis: XlsxCoreChartAxisRecord | undefined,
  defaultCrossing: "zero" | "maximum" = "zero",
): XmlElementNode {
  if (typeof axis?.crossesAt === "number") return valueNode("crossesAt", axis.crossesAt);
  const value = axis?.crossesAt === "maximum" ? "max"
    : axis?.crossesAt === "minimum" ? "min"
      : axis?.crossesAt === "zero" ? "autoZero"
        : defaultCrossing === "maximum" ? "max" : "autoZero";
  return valueNode("crosses", value);
}

function writeRichText(value: string, style: XlsxCoreChartTextStyleRecord | undefined): XmlElementNode {
  return c("rich", [], [
    a("bodyPr"),
    a("lstStyle"),
    a("p", [], [a("r", [], [
      a("rPr", [attr("lang", "en-US"), ...textStyleAttributes(style)], textStyleChildren(style)),
      a("t", [], [{ type: "text", value }]),
    ]), a("endParaRPr", [attr("lang", "en-US")])]),
  ]);
}

function writeAxisTitle(
  title: XlsxCoreChartTextRecord | undefined,
  context: ChartWriteContext,
): XmlElementNode | undefined {
  if (!title || (!title.text && !title.source)) return undefined;
  const text = title.source
    ? c("tx", [], [formulaReference(
        "strRef",
        cellFormula(title.source, context.sheetNames),
        rangeForCell(title.source),
        context,
      )])
    : c("tx", [], [writeRichText(title.text ?? "", title.style)]);
  const textProperties = writeTextProperties(title.style);
  return c("title", [], [
    text,
    c("layout"),
    valueNode("overlay", false),
    ...(textProperties ? [textProperties] : []),
  ]);
}

function writeCategoryAxis(
  categoryAxisId: number,
  valueAxisId: number,
  defaultPosition: "b" | "l" | "r" | "t",
  defaultCrossing: "zero" | "maximum",
  axis: XlsxCoreChartAxisRecord | undefined,
  visible: boolean,
  context: ChartWriteContext,
): XmlElementNode {
  const title = writeAxisTitle(axis?.title, context);
  const textProperties = writeTextProperties(undefined, axis?.labelRotation);
  const position = axis?.position === "top" ? "t"
    : axis?.position === "right" ? "r"
      : axis?.position === "left" ? "l"
        : axis?.position === "bottom" ? "b"
          : defaultPosition;
  const localName = axis?.axisType === "date" ? "dateAx" : "catAx";
  return c(localName, [], [
    valueNode("axId", categoryAxisId),
    writeScaling(axis),
    valueNode("delete", !visible),
    valueNode("axPos", position),
    ...(axis?.majorGridlines ? [writeGridlines("majorGridlines", axis.majorGridlines)] : []),
    ...(axis?.minorGridlines ? [writeGridlines("minorGridlines", axis.minorGridlines)] : []),
    ...(title ? [title] : []),
    ...(axis?.numberFormat
      ? [c("numFmt", [attr("formatCode", axis.numberFormat), attr("sourceLinked", "0")])]
      : []),
    valueNode("majorTickMark", "none"),
    valueNode("minorTickMark", "none"),
    valueNode("tickLblPos", "nextTo"),
    ...(textProperties ? [textProperties] : []),
    valueNode("crossAx", valueAxisId),
    writeCrossing(axis, defaultCrossing),
    valueNode("auto", true),
    ...(localName === "catAx"
      ? [
          valueNode("lblAlgn", "ctr"),
          valueNode("lblOffset", 100),
          valueNode("noMultiLvlLbl", false),
        ]
      : [
          valueNode("lblOffset", 100),
          valueNode("baseTimeUnit", "days"),
          ...(axis?.majorUnit !== undefined ? [valueNode("majorUnit", axis.majorUnit)] : []),
          ...(axis?.minorUnit !== undefined ? [valueNode("minorUnit", axis.minorUnit)] : []),
        ]),
  ]);
}

function writeValueAxis(
  axisId: number,
  crossingAxisId: number,
  position: "b" | "l" | "r" | "t",
  defaultCrossing: "zero" | "maximum",
  axis: XlsxCoreChartAxisRecord | undefined,
  visible: boolean,
  showDefaultGridlines: boolean,
  context: ChartWriteContext,
): XmlElementNode {
  const title = writeAxisTitle(axis?.title, context);
  const textProperties = writeTextProperties(undefined, axis?.labelRotation);
  const axisPosition = axis?.position === "top" ? "t"
    : axis?.position === "right" ? "r"
      : axis?.position === "left" ? "l"
        : axis?.position === "bottom" ? "b" : position;
  const majorGridlines = axis?.majorGridlines ?? (showDefaultGridlines ? {} : undefined);
  return c("valAx", [], [
    valueNode("axId", axisId),
    writeScaling(axis),
    valueNode("delete", !visible),
    valueNode("axPos", axisPosition),
    ...(majorGridlines ? [writeGridlines("majorGridlines", majorGridlines)] : []),
    ...(axis?.minorGridlines ? [writeGridlines("minorGridlines", axis.minorGridlines)] : []),
    ...(title ? [title] : []),
    c("numFmt", [
      attr("formatCode", axis?.numberFormat ?? "General"),
      attr("sourceLinked", axis?.numberFormat ? "0" : "1"),
    ]),
    valueNode("majorTickMark", "none"),
    valueNode("minorTickMark", "none"),
    valueNode("tickLblPos", "nextTo"),
    ...(textProperties ? [textProperties] : []),
    valueNode("crossAx", crossingAxisId),
    writeCrossing(axis, defaultCrossing),
    valueNode("crossBetween", "between"),
    ...(axis?.majorUnit !== undefined ? [valueNode("majorUnit", axis.majorUnit)] : []),
    ...(axis?.minorUnit !== undefined ? [valueNode("minorUnit", axis.minorUnit)] : []),
  ]);
}

function writeTitle(chart: XlsxCoreChartRecord, context: ChartWriteContext): XmlElementNode | undefined {
  if (!chart.showTitle || (!chart.title && !chart.titleSource)) return undefined;
  const text = chart.titleSource
    ? c("tx", [], [formulaReference(
        "strRef",
        cellFormula(chart.titleSource, context.sheetNames),
        rangeForCell(chart.titleSource),
        context,
      )])
    : c("tx", [], [writeRichText(chart.title ?? "", chart.titleStyle)]);
  const textProperties = writeTextProperties(chart.titleStyle);
  return c("title", [], [
    text,
    c("layout"),
    valueNode("overlay", chart.titleOverlay ?? false),
    ...(textProperties ? [textProperties] : []),
  ]);
}

function writeLegend(chart: XlsxCoreChartRecord): XmlElementNode | undefined {
  if (!chart.showLegend) return undefined;
  const position = chart.legendPosition === "bottom" ? "b"
    : chart.legendPosition === "left" ? "l"
      : chart.legendPosition === "top" ? "t"
      : chart.legendPosition === "topRight" ? "tr" : "r";
  const textProperties = writeTextProperties(chart.legendStyle);
  return c("legend", [], [
    valueNode("legendPos", position),
    c("layout"),
    valueNode("overlay", chart.legendOverlay ?? false),
    ...(textProperties ? [textProperties] : []),
  ]);
}

function createChartWriteGroups(chart: XlsxCoreChartRecord): ChartWriteGroup[] {
  const byKey = new Map<string, ChartWriteGroup>();
  chart.series.forEach((series, index) => {
    const type = series.chartType ?? chart.type;
    const axisGroup = series.axisGroup ?? "primary";
    if (!CHART_TYPES.has(type) || !comboTypeIsCompatible(chart.type, type)) {
      invalidFile("A chart contains an incompatible series type.");
    }
    if (!isAxialChartType(type) && axisGroup === "secondary") {
      invalidFile("A circular chart series cannot use secondary axes.");
    }
    if (type === "scatter" && chart.type !== "scatter" && axisGroup !== "secondary") {
      invalidFile("A scatter overlay must use secondary axes.");
    }
    const key = `${axisGroup}:${type}`;
    let group = byKey.get(key);
    if (!group) {
      group = { axisGroup, type, series: [] };
      byKey.set(key, group);
    }
    group.series.push({ index, series });
  });
  const groups = [...byKey.values()].sort((left, right) => (
    (left.axisGroup === "primary" ? 0 : 1) - (right.axisGroup === "primary" ? 0 : 1)
    || (left.type === chart.type ? 0 : 1) - (right.type === chart.type ? 0 : 1)
    || left.series[0]!.index - right.series[0]!.index
  ));
  if (
    groups.some((group) => group.axisGroup === "secondary" && isAxialChartType(group.type))
    && !groups.some((group) => group.axisGroup === "primary" && isAxialChartType(group.type))
  ) invalidFile("A chart with secondary-axis series must also contain a primary-axis series.");
  for (const axisGroup of ["primary", "secondary"] as const) {
    const axialTypes = groups
      .filter((group) => group.axisGroup === axisGroup && isAxialChartType(group.type))
      .map((group) => group.type);
    if (axialTypes.includes("scatter") && axialTypes.some((type) => type !== "scatter")) {
      invalidFile("Scatter and categorical series cannot share one chart axis group.");
    }
  }
  return groups;
}

export function writeSpreadsheetMlChart(
  chart: XlsxCoreChartRecord,
  workbook: XlsxCoreWorkbookRecord,
  chartIndex: number,
): Uint8Array {
  if (!CHART_TYPES.has(chart.type) || chart.series.length === 0 || chart.series.length > MAX_CHART_SERIES) {
    invalidFile("A chart has an invalid type or series count.");
  }
  for (const axis of Object.values(chart.axes ?? {})) {
    if (!axis?.logarithmic) continue;
    const logBase = axis.logBase ?? 10;
    if (!Number.isFinite(logBase) || logBase < 2 || logBase > 1_000) {
      invalidFile("A chart logarithm base is invalid.");
    }
  }
  const primaryCategoryAxisId = 100_000 + chartIndex * 10;
  const primaryValueAxisId = primaryCategoryAxisId + 1;
  const secondaryCategoryAxisId = primaryCategoryAxisId + 2;
  const secondaryValueAxisId = primaryCategoryAxisId + 3;
  const primaryAxisIds = [primaryCategoryAxisId, primaryValueAxisId] as const;
  const secondaryAxisIds = [secondaryCategoryAxisId, secondaryValueAxisId] as const;
  const context = createChartWriteContext(workbook);
  const groups = createChartWriteGroups(chart);
  const groupNodes = groups.map((group) => writeChartGroup(
    chart,
    group,
    context,
    isAxialChartType(group.type)
      ? group.axisGroup === "secondary" ? secondaryAxisIds : primaryAxisIds
      : undefined,
  ));
  const primaryGroups = groups.filter((group) => (
    group.axisGroup === "primary" && isAxialChartType(group.type)
  ));
  const secondaryGroups = groups.filter((group) => (
    group.axisGroup === "secondary" && isAxialChartType(group.type)
  ));
  const primaryIsNumericXY = primaryGroups[0]
    ? isNumericXYChartType(primaryGroups[0].type)
    : false;
  const secondaryIsNumericXY = secondaryGroups[0]
    ? isNumericXYChartType(secondaryGroups[0].type)
    : false;
  const axes: XmlElementNode[] = [];
  if (primaryGroups.length > 0) {
    axes.push(
      primaryIsNumericXY
        ? writeValueAxis(
            primaryCategoryAxisId,
            primaryValueAxisId,
            "b",
            "zero",
            chart.axes?.primaryCategory,
            chart.showCategoryAxis,
            false,
            context,
          )
        : writeCategoryAxis(
            primaryCategoryAxisId,
            primaryValueAxisId,
            chart.type === "bar" ? "l" : "b",
            "zero",
            chart.axes?.primaryCategory,
            chart.showCategoryAxis,
            context,
          ),
      writeValueAxis(
        primaryValueAxisId,
        primaryCategoryAxisId,
        chart.type === "bar" ? "b" : "l",
        "zero",
        chart.axes?.primaryValue,
        chart.showValueAxis,
        chart.showGridlines,
        context,
      ),
    );
  }
  if (secondaryGroups.length > 0) {
    axes.push(
      secondaryIsNumericXY
        ? writeValueAxis(
            secondaryCategoryAxisId,
            secondaryValueAxisId,
            "t",
            "maximum",
            chart.axes?.secondaryCategory,
            true,
            false,
            context,
          )
        : writeCategoryAxis(
            secondaryCategoryAxisId,
            secondaryValueAxisId,
            chart.type === "bar" ? "r" : "t",
            "maximum",
            chart.axes?.secondaryCategory,
            true,
            context,
          ),
      writeValueAxis(
        secondaryValueAxisId,
        secondaryCategoryAxisId,
        chart.type === "bar" ? "t" : "r",
        "maximum",
        chart.axes?.secondaryValue,
        true,
        primaryGroups.length === 0 && chart.showGridlines,
        context,
      ),
    );
  }
  const title = writeTitle(chart, context);
  const legend = writeLegend(chart);
  const plotAreaShape = writeShapeProperties(chart.plotAreaStyle);
  const chartAreaShape = writeShapeProperties(chart.chartAreaStyle);
  const pivotSource = chart.pivotSource
    ? c("pivotSource", [], [
        c("name", [], [{
          type: "text",
          value: pivotSourceName(chart.pivotSource, context.sheetNames),
        }]),
        valueNode("fmtId", chart.pivotSource.formatId),
      ])
    : undefined;
  const root = c("chartSpace", [], [
    valueNode("date1904", workbook.dateSystem === "1904"),
    valueNode("lang", "en-US"),
    valueNode("roundedCorners", false),
    ...(pivotSource ? [pivotSource] : []),
    c("chart", [], [
      ...(title ? [title] : []),
      valueNode("autoTitleDeleted", !title),
      c("plotArea", [], [c("layout"), ...groupNodes, ...axes, ...(plotAreaShape ? [plotAreaShape] : [])]),
      ...(legend ? [legend] : []),
      valueNode("plotVisOnly", !(chart.includeHiddenRows ?? false)),
      valueNode("dispBlanksAs", chart.blankCellMode === "zero"
        ? "zero" : chart.blankCellMode === "connect" ? "span" : "gap"),
      valueNode("showDLblsOverMax", false),
    ]),
    ...(chartAreaShape ? [chartAreaShape] : []),
  ]);
  return writeXml({
    ...root,
    namespaces: [
      {prefix: "c", namespaceUri: CHART_NAMESPACE},
      {prefix: "a", namespaceUri: DRAWING_NAMESPACE},
    ],
  });
}
