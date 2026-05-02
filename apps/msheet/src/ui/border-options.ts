import type { BorderPreset } from "@msheet/core/borders";
import type { BorderLineStyle } from "@msheet/core/types";

export const BORDER_STROKE_OPTIONS: Array<{
  value: string;
  label: string;
  width: number;
  lineStyle: BorderLineStyle;
}> = [
  { value: "thin", label: "Thin", width: 1, lineStyle: "solid" },
  { value: "medium", label: "Medium", width: 2, lineStyle: "solid" },
  { value: "thick", label: "Thick", width: 3, lineStyle: "solid" },
  { value: "dotted", label: "Dotted", width: 1, lineStyle: "dotted" },
  { value: "dashed", label: "Dashed", width: 1, lineStyle: "dashed" },
  { value: "double", label: "Double", width: 3, lineStyle: "double" },
];

export const BORDER_PRESET_OPTIONS: Array<{ value: BorderPreset; label: string }> = [
  { value: "all", label: "All Borders" },
  { value: "inner", label: "Inside Borders" },
  { value: "horizontal", label: "Inner Horizontal Borders" },
  { value: "vertical", label: "Inner Vertical Borders" },
  { value: "outer", label: "Outside Borders" },
  { value: "left", label: "Left Border" },
  { value: "top", label: "Top Border" },
  { value: "bottom", label: "Bottom Border" },
  { value: "right", label: "Right Border" },
  { value: "none", label: "No Borders" },
];
