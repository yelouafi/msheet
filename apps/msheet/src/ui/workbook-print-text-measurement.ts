import {getPrintTextFontCss, type PrintTextFont} from "@msheet/renderer";

let context: CanvasRenderingContext2D | undefined;
const widths = new Map<string, number>();
/** Browser effect: CSS pixels for the exact printed font (already scaled). */
export function measurePrintTextWidthPx(text: string, font: PrintTextFont): number {
  const cssFont = getPrintTextFontCss(font), key = JSON.stringify([cssFont, text]);
  const cached = widths.get(key);
  if (cached !== undefined) return cached;
  context ??= document.createElement("canvas").getContext("2d") ?? undefined;
  if (!context) throw new Error("Print text measurement requires a 2D canvas context.");
  context.font = cssFont;
  const width = context.measureText(text).width;
  widths.set(key, width);
  return width;
}
