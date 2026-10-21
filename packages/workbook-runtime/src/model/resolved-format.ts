import {resolveColor, resolvedColorHex, type ColorTheme, type ColorSpec} from "@msheet/core/colors";
import type {CellFormat, ConcreteCellFormat, ResolvedCellFormat, BorderEdge, ResolvedBorder} from "@msheet/core/types";
import {ownData, type Immutable} from "../internal/owned-data";

export function resolveCellFormat(format: Immutable<CellFormat> | undefined, theme?: ColorTheme, defaultText?: ColorSpec): Immutable<ResolvedCellFormat> | undefined {
  if (!format && defaultText === undefined) return undefined;
  const {textColor, bgColor, ...rest} = format ?? {};
  return ownData({...rest, ...(textColor === undefined && defaultText === undefined ? {} : {textColor: resolveColor(textColor ?? defaultText!, theme)}),
    ...(bgColor === undefined ? {} : {bgColor: resolveColor(bgColor, theme)})});
}
export function resolveBorder(edge: Immutable<BorderEdge>, theme?: ColorTheme): Immutable<ResolvedBorder> {
  const contribution = (value: Immutable<NonNullable<BorderEdge["start"]>>) => ({...value, style: {...value.style, color: resolveColor(value.style.color, theme)}});
  return ownData({...(edge.start ? {start: contribution(edge.start)} : {}), ...(edge.end ? {end: contribution(edge.end)} : {})});
}
/** Shared boundary for fixed filter, sort and menu colors. */
export function concreteEffectiveFormat(entry: {readonly format?: Immutable<ResolvedCellFormat>; readonly textColorAutomatic: boolean}): ConcreteCellFormat | undefined {
  if (!entry.format) return undefined;
  const {textColor, bgColor, ...rest} = entry.format;
  return {...rest, ...(textColor && !entry.textColorAutomatic ? {textColor: resolvedColorHex(textColor)} : {}), ...(bgColor ? {bgColor: resolvedColorHex(bgColor)} : {})};
}
