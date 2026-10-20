import {
  tokenizeXml,
  type XmlStartElementToken,
} from "@msheet/ooxml";
import {
  XlsxWorkbookFormatError,
  type XlsxCompatibilityWarningCode,
} from "./xlsx-workbook";

const DRAWINGML_NAMESPACE =
  "http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_DRAWINGML_NAMESPACE =
  "http://purl.oclc.org/ooxml/drawingml/main";
const THEME_COLOR_NAMES = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
] as const;
// Numeric SpreadsheetML cell slots start lt1, dk1, lt2, dk2; the theme
// parser and named DrawingML/chart references retain dk1, lt1, dk2, lt2.
const SPREADSHEETML_THEME_COLOR_NAMES = [
  "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4",
  "accent5", "accent6", "hlink", "folHlink",
] as const satisfies readonly (typeof THEME_COLOR_NAMES[number])[];
const SPREADSHEETML_THEME_COLOR_INDEX = SPREADSHEETML_THEME_COLOR_NAMES.map(
  (name) => THEME_COLOR_NAMES.indexOf(name),
);
const THEME_COLOR_NAME_SET = new Set<string>(THEME_COLOR_NAMES);

const DEFAULT_INDEXED_COLORS = [
  "#000000", "#ffffff", "#ff0000", "#00ff00", "#0000ff", "#ffff00", "#ff00ff", "#00ffff",
  "#000000", "#ffffff", "#ff0000", "#00ff00", "#0000ff", "#ffff00", "#ff00ff", "#00ffff",
  "#800000", "#008000", "#000080", "#808000", "#800080", "#008080", "#c0c0c0", "#808080",
  "#9999ff", "#993366", "#ffffcc", "#ccffff", "#660066", "#ff8080", "#0066cc", "#ccccff",
  "#000080", "#ff00ff", "#ffff00", "#00ffff", "#800080", "#800000", "#008080", "#0000ff",
  "#00ccff", "#ccffff", "#ccffcc", "#ffff99", "#99ccff", "#ff99cc", "#cc99ff", "#ffcc99",
  "#3366ff", "#33cccc", "#99cc00", "#ffcc00", "#ff9900", "#ff6600", "#666699", "#969696",
  "#003366", "#339966", "#003300", "#333300", "#993300", "#993366", "#333399", "#333333",
] as const;

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

export interface SpreadsheetMlTheme {
  readonly colors: readonly (string | undefined)[];
}

export interface SpreadsheetMlColorSpec {
  readonly rgb?: string;
  readonly theme?: number;
  readonly indexed?: number;
  readonly automatic?: boolean;
  readonly tint?: number;
}

export interface SpreadsheetMlThemeWarningSink {
  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void;
}

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function isDrawingMlNamespace(namespaceUri: string | null): boolean {
  return namespaceUri === DRAWINGML_NAMESPACE || namespaceUri === STRICT_DRAWINGML_NAMESPACE;
}

function isParent(frame: ElementFrame | undefined, localName: string): boolean {
  return frame?.localName === localName && isDrawingMlNamespace(frame.namespaceUri);
}

function attribute(token: XmlStartElementToken, localName: string): string | undefined {
  return token.attributes.find((candidate) => (
    candidate.name.localName === localName && candidate.name.namespaceUri === null
  ))?.value;
}

function parseRgb(value: string | undefined, label: string): string | undefined {
  if (value === undefined) return undefined;
  const normalized = value.trim();
  if (!/^[0-9a-f]{6}$/i.test(normalized)) {
    return invalidFile(`${label} is invalid: ${JSON.stringify(value)}.`);
  }
  return `#${normalized.toLowerCase()}`;
}

export function parseSpreadsheetMlTheme(
  bytes: Uint8Array,
  warnings: SpreadsheetMlThemeWarningSink,
): SpreadsheetMlTheme {
  const stack: ElementFrame[] = [];
  const colors = new Map<string, string>();
  const seenThemeColors = new Set<string>();
  let rootSeen = false;
  let colorSchemeSeen = false;
  let currentThemeColor: string | null = null;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (ended && THEME_COLOR_NAME_SET.has(ended.localName) && isDrawingMlNamespace(ended.namespaceUri)) {
        currentThemeColor = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "theme"
        || !isDrawingMlNamespace(token.name.namespaceUri)
      ) invalidFile("The workbook theme part has an invalid root element.");
      rootSeen = true;
    } else if (isDrawingMlNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "clrScheme" && isParent(parent, "themeElements")) {
        if (colorSchemeSeen) invalidFile("The workbook theme contains duplicate color schemes.");
        colorSchemeSeen = true;
      } else if (THEME_COLOR_NAME_SET.has(token.name.localName) && isParent(parent, "clrScheme")) {
        currentThemeColor = token.name.localName;
        if (seenThemeColors.has(currentThemeColor)) {
          invalidFile("The workbook theme contains a duplicate scheme color.");
        }
        seenThemeColors.add(currentThemeColor);
      } else if (currentThemeColor && isParent(parent, currentThemeColor)) {
        if (colors.has(currentThemeColor)) {
          invalidFile("A theme scheme color contains multiple color definitions.");
        }
        let color: string | undefined;
        if (token.name.localName === "srgbClr") {
          color = parseRgb(attribute(token, "val"), "A theme RGB color");
        } else if (token.name.localName === "sysClr") {
          color = parseRgb(attribute(token, "lastClr"), "A theme system-color fallback");
          if (!color) {
            const systemColor = attribute(token, "val");
            color = systemColor === "windowText"
              ? "#000000"
              : systemColor === "window" ? "#ffffff" : undefined;
          }
        } else {
          warnings.add(
            "unsupported-cell-style",
            "A non-RGB theme color could not be resolved to a concrete cell color.",
          );
        }
        if (color) colors.set(currentThemeColor, color);
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen) invalidFile("The workbook theme part is empty.");
  if (!colorSchemeSeen) invalidFile("The workbook theme has no color scheme.");
  return { colors: THEME_COLOR_NAMES.map((name) => colors.get(name)) };
}

function clamp(value: number, minimum: number, maximum: number): number {
  return Math.min(maximum, Math.max(minimum, value));
}

function hueToRgb(p: number, q: number, hue: number): number {
  let normalized = hue;
  if (normalized < 0) normalized += 1;
  if (normalized > 1) normalized -= 1;
  if (normalized < 1 / 6) return p + (q - p) * 6 * normalized;
  if (normalized < 1 / 2) return q;
  if (normalized < 2 / 3) return p + (q - p) * (2 / 3 - normalized) * 6;
  return p;
}

export function applySpreadsheetMlTint(color: string, tint: number): string {
  if (!Number.isFinite(tint) || tint < -1 || tint > 1) {
    return invalidFile("A SpreadsheetML color tint must be between -1 and 1.");
  }
  if (tint === 0) return color.toLowerCase();
  const match = color.match(/^#([0-9a-f]{6})$/i);
  if (!match) return invalidFile(`A resolved style color is invalid: ${JSON.stringify(color)}.`);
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
  const luminanceByte = Math.floor(luminance * 255);
  luminance = Math.floor(tint < 0
    ? luminanceByte * (1 + tint)
    : luminanceByte * (1 - tint) + 255 * tint) / 255;
  let resolvedRed = luminance;
  let resolvedGreen = luminance;
  let resolvedBlue = luminance;
  if (saturation !== 0) {
    const q = luminance < 0.5
      ? luminance * (1 + saturation)
      : luminance + saturation - luminance * saturation;
    const p = 2 * luminance - q;
    resolvedRed = hueToRgb(p, q, hue + 1 / 3);
    resolvedGreen = hueToRgb(p, q, hue);
    resolvedBlue = hueToRgb(p, q, hue - 1 / 3);
  }
  const channel = (value: number) => Math.round(clamp(value, 0, 1) * 255)
    .toString(16)
    .padStart(2, "0");
  return `#${channel(resolvedRed)}${channel(resolvedGreen)}${channel(resolvedBlue)}`;
}

export function resolveSpreadsheetMlColor(
  color: SpreadsheetMlColorSpec | undefined,
  theme: SpreadsheetMlTheme | undefined,
  indexedColors: readonly (string | undefined)[],
  warnings: SpreadsheetMlThemeWarningSink,
  warnOnLinkedColor: boolean = true,
): string | undefined {
  if (!color) return undefined;
  let resolved = color.rgb;
  if (color.theme !== undefined) {
    const namedIndex = SPREADSHEETML_THEME_COLOR_INDEX[color.theme];
    resolved = namedIndex === undefined ? undefined : theme?.colors[namedIndex];
    if (warnOnLinkedColor && resolved) {
      warnings.add(
        "unsupported-cell-style",
        "Theme-linked cell colors are imported as concrete RGB colors.",
      );
    } else if (!resolved) {
      warnings.add(
        "unsupported-cell-style",
        "A theme-linked cell color could not be resolved and uses the supported model default.",
      );
    }
  } else if (color.indexed !== undefined) {
    resolved = indexedColors[color.indexed] ?? DEFAULT_INDEXED_COLORS[color.indexed];
    if (warnOnLinkedColor && resolved) {
      warnings.add(
        "unsupported-cell-style",
        "Indexed cell colors are imported as concrete RGB colors.",
      );
    } else if (!resolved) {
      warnings.add(
        "unsupported-cell-style",
        "A reserved or unknown indexed cell color uses the supported model default.",
      );
    }
  } else if (color.automatic) {
    warnings.add(
      "unsupported-cell-style",
      "Automatic cell colors use the supported model default.",
    );
  }
  return resolved && color.tint !== undefined
    ? applySpreadsheetMlTint(resolved, color.tint)
    : resolved;
}
