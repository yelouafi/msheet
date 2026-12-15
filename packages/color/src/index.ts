/** Generic authored colors. No workbook or file-format policy belongs here. */
export const COLOR_THEME_SLOTS = Object.freeze(["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"] as const);
export type ColorThemeSlot = typeof COLOR_THEME_SLOTS[number];
export type ColorSpec = string | {readonly kind: "theme"; readonly slot: ColorThemeSlot; readonly tint?: number};
export interface ColorTheme {readonly colors: Readonly<Record<ColorThemeSlot, string>>}
export const OFFICE_COLOR_THEME: ColorTheme = Object.freeze({colors: Object.freeze({
  lt1: "#ffffff", dk1: "#000000", lt2: "#e7e6e6", dk2: "#44546a",
  accent1: "#4472c4", accent2: "#ed7d31", accent3: "#a5a5a5", accent4: "#ffc000",
  accent5: "#5b9bd5", accent6: "#70ad47", hlink: "#0563c1", folHlink: "#954f72",
})});
export function normalizeRgb(value: unknown): string | undefined {
  if (typeof value !== "string") return undefined;
  const text = value.trim();
  if (/^#[0-9a-f]{6}$/i.test(text)) return text.toLowerCase();
  if (/^#[0-9a-f]{3}$/i.test(text)) return "#" + [...text.slice(1)].map(c => c + c).join("").toLowerCase();
  return undefined;
}
function record(value: unknown, fields: readonly string[]): Record<string, unknown> {
  if (!value || typeof value !== "object" || Array.isArray(value)
    || ![Object.prototype, null].includes(Object.getPrototypeOf(value))
    || Reflect.ownKeys(value).some(key => typeof key !== "string" || !fields.includes(key)
      || !("value" in Object.getOwnPropertyDescriptor(value, key)!))) throw new TypeError("Invalid color record.");
  return value as Record<string, unknown>;
}
export function normalizeColorSpec(input: unknown): ColorSpec {
  if (typeof input === "string") {
    const rgb = normalizeRgb(input);
    if (!rgb) throw new TypeError("Invalid RGB color.");
    return rgb;
  }
  const value = record(input, ["kind", "slot", "tint"]);
  if (value.kind !== "theme" || !COLOR_THEME_SLOTS.includes(value.slot as ColorThemeSlot)) throw new TypeError("Invalid theme color slot.");
  if (value.tint !== undefined && (typeof value.tint !== "number" || !Number.isFinite(value.tint) || value.tint < -1 || value.tint > 1))
    throw new TypeError("A color tint must be between -1 and 1.");
  return Object.freeze({kind: "theme", slot: value.slot as ColorThemeSlot, ...(value.tint ? {tint: value.tint as number} : {})});
}
export function normalizeColorTheme(input: unknown): ColorTheme {
  const value = record(input, ["colors"]), colors = record(value.colors, COLOR_THEME_SLOTS);
  const result = {} as Record<ColorThemeSlot, string>;
  for (const slot of COLOR_THEME_SLOTS) {
    const color = normalizeRgb(colors[slot]);
    if (!color) throw new TypeError("A color palette requires twelve RGB slots.");
    result[slot] = color;
  }
  return Object.freeze({colors: Object.freeze(result)});
}
export function colorSpecKey(input: ColorSpec): string {
  const color = normalizeColorSpec(input);
  return typeof color === "string" ? `rgb:${color}` : `theme:${color.slot}:${color.tint ?? 0}`;
}
export const colorSpecsEqual = (left: ColorSpec, right: ColorSpec): boolean => colorSpecKey(left) === colorSpecKey(right);

declare const resolvedColorBrand: unique symbol;
/** Opaque value object: cannot be passed back as an authored color or a string. */
export interface ResolvedColor {readonly [resolvedColorBrand]: true}
// Plain immutable data remains compatible with consumers' owned snapshot graphs.
type ColorValue = ResolvedColor & {readonly hex: string};
export function resolveColor(input: ColorSpec, theme: ColorTheme = OFFICE_COLOR_THEME): ResolvedColor {
  const color = normalizeColorSpec(input);
  const hex = typeof color === "string" ? color : applyTint(theme.colors[color.slot], color.tint ?? 0);
  return Object.freeze({hex}) as ColorValue;
}
/** Unwrap only at a concrete-color or presentation boundary. */
export const resolvedColorHex = (color: ResolvedColor): string => (color as ColorValue).hex;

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

export function applyTint(color: string, tint: number): string {
  if (!Number.isFinite(tint) || tint < -1 || tint > 1) {
    throw new TypeError("A color tint must be between -1 and 1.");
  }
  const match = color.match(/^#([0-9a-f]{6})$/i);
  if (!match) throw new TypeError(`An RGB color is invalid: ${JSON.stringify(color)}.`);
  if (tint === 0) return color.toLowerCase();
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
