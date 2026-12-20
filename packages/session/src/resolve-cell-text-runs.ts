import {resolveColor, resolvedColorHex, type ColorTheme} from "@msheet/core/colors";
import {normalizeCellFontSize} from "@msheet/core/cell-format";
import type {CellTextRunFont, CellTextRun} from "@msheet/core/types";
import type {DeepReadonly} from "@msheet/core/readonly";
import type {FormattedCellDisplay} from "./cell-display";

export interface ResolvedCellTextRun {
  readonly text: string;
  readonly font?: Omit<CellTextRunFont, "textColor"> & {readonly textColor?: string};
}

function normalizeRunFont(source: DeepReadonly<CellTextRunFont> | undefined, theme: ColorTheme): ResolvedCellTextRun["font"] {
  const {fontFamily, fontSize, textColor, ...overrides} = source ?? {};
  const family = fontFamily?.trim();
  const size = normalizeCellFontSize(fontSize);
  const font = {...overrides, ...(family ? {fontFamily: family} : {}), ...(size !== undefined ? {fontSize: size} : {}),
    ...(textColor !== undefined ? {textColor: resolvedColorHex(resolveColor(textColor, theme))} : {})};
  return Object.keys(font).length ? font : undefined;
}

function equalRunFonts(left: ResolvedCellTextRun["font"], right: ResolvedCellTextRun["font"]): boolean {
  if (left === right) return true;
  if (!left || !right) return false;
  const keys = Object.keys(left) as (keyof NonNullable<ResolvedCellTextRun["font"]>)[];
  return keys.length === Object.keys(right).length && keys.every(key => left[key] === right[key]);
}

/** Publish normalised run overrides without merging in the cell font. */
export function resolveCellTextRuns(cell: {readonly value: unknown; readonly source?: {readonly kind: string}; readonly richText?: DeepReadonly<readonly CellTextRun[]>} | undefined, display: FormattedCellDisplay,
  theme: ColorTheme): readonly ResolvedCellTextRun[] | undefined {
  const value = cell?.value, offset = display.valueOffset;
  if (!cell?.richText || cell.source?.kind !== "text" || typeof value !== "string" || !display.text || display.fill
    || offset === undefined || display.text.slice(offset, offset + value.length) !== value) return undefined;
  const runs: ResolvedCellTextRun[] = [];
  const append = (text: string, font?: ResolvedCellTextRun["font"]) => {
    const previous = runs[runs.length - 1];
    if (previous && equalRunFonts(previous.font, font)) runs[runs.length - 1] = {...previous, text: previous.text + text};
    else runs.push({text, ...(font ? {font} : {})});
  };
  if (offset > 0) append(display.text.slice(0, offset));
  for (const run of cell.richText) append(run.text, normalizeRunFont(run.font, theme));
  const suffix = display.text.slice(offset + value.length);
  if (suffix) append(suffix);
  return runs;
}
