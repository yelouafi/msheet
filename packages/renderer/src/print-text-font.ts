export interface PrintTextFont {
  family: string;
  /** Already includes the print scale. */
  sizePt: number;
  weight: "normal" | "bold";
  style: "normal" | "italic";
}
export const PRINT_TEXT_PADDING_MM = 1;
export function getPrintTextFontCss(font: PrintTextFont, lineHeight?: number): string {
  const family = /[,"']/.test(font.family) ? font.family : `"${font.family}"`;
  const size = `${font.sizePt}pt${lineHeight === undefined ? "" : `/${lineHeight}`}`;
  return `${font.style} ${font.weight} ${size} ${family}`;
}
