import {normalizeColorTheme, OFFICE_COLOR_THEME, type ColorTheme} from "@msheet/color";

/** Defaults for theme fonts/effects only: source Office theme metadata is not retained. */
export function writeSpreadsheetMlTheme(input: ColorTheme = OFFICE_COLOR_THEME): Uint8Array {
  const theme = normalizeColorTheme(input);
  const names = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"] as const;
  const solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  const line = `<a:ln w="9525" cap="flat" cmpd="sng" algn="ctr">${solid}<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>`;
  const font = '<a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>';
  return new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Workbook colors"><a:themeElements>
<a:clrScheme name="Workbook colors">${names.map(name => `<a:${name}><a:srgbClr val="${theme.colors[name].slice(1).toUpperCase()}"/></a:${name}>`).join("")}</a:clrScheme>
<a:fontScheme name="Default"><a:majorFont>${font}</a:majorFont><a:minorFont>${font}</a:minorFont></a:fontScheme>
<a:fmtScheme name="Default"><a:fillStyleLst>${solid.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${line.repeat(3)}</a:lnStyleLst><a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${solid.repeat(3)}</a:bgFillStyleLst></a:fmtScheme>
</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`);
}
