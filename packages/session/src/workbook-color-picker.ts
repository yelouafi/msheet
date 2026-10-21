import {COLOR_THEME_SLOTS, colorSpecKey, colorSpecsEqual, resolveColor, resolvedColorHex, type ColorSpec, type ColorTheme} from "@msheet/core/colors";
import {ownData} from "@msheet/core/owned-data";

// SpreadsheetML values used by Excel's common lighter/darker theme choices.
// Keep the serialized floats rather than rounding to display percentages.
const TINTS = [0, 0.7999816888943144, 0.5999938962981048, 0.499984740745262,
  0.3999755851924192, -0.249977111117893, -0.499984740745262, -0.749992370372631] as const;

/** Raw selected identity and independently derived presentation. Never a draft. */
export function getWorkbookColorPickerReadModel(palette: ColorTheme, spec: ColorSpec | undefined, explicit: boolean, implicitSource: "default" | "hyperlink" = "default") {
  return ownData({spec, explicit, source: explicit ? "explicit" as const : implicitSource, key: spec === undefined ? undefined : colorSpecKey(spec),
    preview: spec === undefined ? undefined : resolvedColorHex(resolveColor(spec, palette)),
    rgbSelection: typeof spec === "string" ? spec : undefined,
    options: TINTS.flatMap(tint => COLOR_THEME_SLOTS.map(slot => {
      const color: ColorSpec = {kind: "theme", slot, ...(tint ? {tint} : {})};
      return {spec: color, slot, tint, key: colorSpecKey(color),
        preview: resolvedColorHex(resolveColor(color, palette)), active: spec !== undefined && colorSpecsEqual(spec, color)};
    })),
  });
}
export type WorkbookColorPickerReadModel = ReturnType<typeof getWorkbookColorPickerReadModel>;
