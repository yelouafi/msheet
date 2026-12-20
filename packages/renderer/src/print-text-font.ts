export interface PrintTextFont {
  family: string;
  /** Already includes the print scale. */
  sizePt: number;
  weight: "normal" | "bold";
  style: "normal" | "italic";
}
export function getPrintTextFontCss(font: PrintTextFont, lineHeightPt?: number): string {
  const family = /[,"']/.test(font.family) ? font.family : `"${font.family}"`;
  const size = `${font.sizePt}pt${lineHeightPt === undefined ? "" : `/${lineHeightPt}pt`}`;
  return `${font.style} ${font.weight} ${size} ${family}`;
}
