import {PIVOT_TABLE_PALETTES} from "@msheet/core/pivot-definition";
import type {XlsxCoreConcreteStyleRecord, XlsxCoreCustomTableStyleRecord, XlsxCorePivotTableRecord, XlsxCoreWorkbookRecord} from "@msheet/xlsx";
import type {CoreDifferentialStyleRegistry} from "./xlsx-codec-cells-styles";
import {stable} from "./xlsx-table-style";
type StyleId = XlsxCorePivotTableRecord["style"]["styleId"];
const NAMES = {none: "MsheetPivotNone", lightGreen: "MsheetPivotLightGreen", mediumGreen: "MsheetPivotMediumGreen"} as const;
export const fixedPivotStyleName = (id: StyleId) => NAMES[id];
function recipe(id: StyleId): {type: string; size?: number; style: XlsxCoreConcreteStyleRecord}[] {
  if (id === "none") return [];
  const palette = PIVOT_TABLE_PALETTES[id];
  // OOXML Pivot roles: totalRow = grand total row, lastColumn = grand total
  // column, firstColumn = row labels. All three subtotal/subheading levels use
  // the same fixed total presentation. Actual Excel precedence/refresh is D.
  const total = {fillColor: palette.totalFill, font: {bold: true}};
  return [
    {type: "firstColumnStripe", size: 1, style: {fillColor: palette.bandedColumnFill}},
    {type: "secondColumnStripe", size: 1, style: {}},
    {type: "firstRowStripe", size: 1, style: {fillColor: palette.bandedRowFill}},
    {type: "secondRowStripe", size: 1, style: {}},
    {type: "firstColumn", style: {fillColor: palette.rowHeaderFill}},
    {type: "headerRow", style: {fillColor: palette.headerFill, font: {bold: true, color: palette.headerText}}},
    ...["firstSubtotalColumn", "secondSubtotalColumn", "thirdSubtotalColumn", "firstSubtotalRow", "secondSubtotalRow", "thirdSubtotalRow", "firstRowSubheading", "secondRowSubheading", "thirdRowSubheading", "lastColumn", "totalRow"].map(type => ({type, style: total})),
  ];
}
export function fixedPivotStyle(id: StyleId, registry: CoreDifferentialStyleRegistry): XlsxCoreCustomTableStyleRecord {
  return {name: NAMES[id], pivot: true, table: false, elements: recipe(id).map(({type, size, style}) => ({type,
    ...(size === undefined ? {} : {size}), differentialStyleIndex: registry.addRequired(style)}))};
}
/** Recognize concrete recipes, allowing only Excel's equivalent stripe defaults. */
export function recognizeFixedPivotStyle(source: XlsxCoreWorkbookRecord, name: string): StyleId | undefined {
  const definition = source.customTableStyles?.find(style => style.name === name);
  if (!definition || !definition.pivot || definition.table) return undefined;
  return (["none", "lightGreen", "mediumGreen"] as const).find(id => {
    const expected = recipe(id);
    const elements = new Map(definition.elements.map(element => [element.type, element]));
    if (elements.size !== definition.elements.length || definition.elements.some(element => !expected.some(item => item.type === element.type))) return false;
    return expected.every(item => {
      const actual = elements.get(item.type);
      // Excel may omit empty second stripes and the OOXML stripe size default.
      if (!actual) return item.type === "secondColumnStripe" || item.type === "secondRowStripe";
      const size = item.size === undefined ? actual.size : actual.size ?? 1;
      const style = actual.differentialStyleIndex === undefined ? {} : source.differentialStyles?.[actual.differentialStyleIndex];
      return size === item.size && stable(style) === stable(item.style);
    });
  });
}
