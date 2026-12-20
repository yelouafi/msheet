import type { CellFormatIconSet } from "@msheet/core/types";

/** Text reservation in unscaled CSS pixels, shared by canvas and print fill. */
export function getConditionalFormatIconSlotWidth(height: number): number {
  return Math.min(20, Math.max(14, height - 2));
}

export interface ConditionalFormatIconPresentation {
  color: string;
  kind: "arrow" | "trafficLight";
  direction: "down" | "right" | "up";
  outlineColor?: string;
  variant: "rimmed" | "unrimmed";
}

interface ConditionalFormatIconPrimitiveStyle {
  fill: string;
  stroke?: string;
  strokeWidth?: number;
}

export interface ConditionalFormatIconCirclePrimitive
  extends ConditionalFormatIconPrimitiveStyle {
  centerX: number;
  centerY: number;
  kind: "circle";
  radius: number;
}

export interface ConditionalFormatIconPolygonPrimitive
  extends ConditionalFormatIconPrimitiveStyle {
  kind: "polygon";
  points: ReadonlyArray<readonly [number, number]>;
}

export interface ConditionalFormatIconRoundedRectPrimitive
  extends ConditionalFormatIconPrimitiveStyle {
  cornerRadius: number;
  height: number;
  kind: "roundedRect";
  width: number;
  x: number;
  y: number;
}

export type ConditionalFormatIconPrimitive =
  | ConditionalFormatIconCirclePrimitive
  | ConditionalFormatIconPolygonPrimitive
  | ConditionalFormatIconRoundedRectPrimitive;

export interface ConditionalFormatIconViewModel
  extends ConditionalFormatIconPresentation {
  primitives: ReadonlyArray<ConditionalFormatIconPrimitive>;
  viewBoxSize: number;
}

const ARROW_COLORS = ["#dc2626", "#eab308", "#16a34a"] as const;
const TRAFFIC_LIGHT_COLORS = ["#dc2626", "#eab308", "#16a34a"] as const;
const DIRECTIONS = ["down", "right", "up"] as const;
const ARROW_UP_POINTS: ReadonlyArray<readonly [number, number]> = [
  [8, 1],
  [14, 7],
  [10, 7],
  [10, 15],
  [6, 15],
  [6, 7],
  [2, 7],
];

export const CONDITIONAL_FORMAT_ICON_VIEW_BOX_SIZE = 16;

export function getConditionalFormatIconPresentation(
  icon: CellFormatIconSet,
): ConditionalFormatIconPresentation {
  const iconIndex = icon.iconIndex;
  if (icon.iconSet === "3Arrows" || icon.iconSet === "3ArrowsGray") {
    return {
      kind: "arrow",
      color: icon.iconSet === "3ArrowsGray" ? "#64748b" : ARROW_COLORS[iconIndex],
      direction: DIRECTIONS[iconIndex],
      variant: "unrimmed",
    };
  }
  return {
    kind: "trafficLight",
    color: TRAFFIC_LIGHT_COLORS[iconIndex],
    direction: DIRECTIONS[iconIndex],
    outlineColor: icon.iconSet === "3TrafficLights2" ? "#475569" : "#334155",
    variant: icon.iconSet === "3TrafficLights2" ? "rimmed" : "unrimmed",
  };
}

export function getConditionalFormatIconViewModel(
  icon: CellFormatIconSet,
): ConditionalFormatIconViewModel {
  const presentation = getConditionalFormatIconPresentation(icon);
  const primitives: ReadonlyArray<ConditionalFormatIconPrimitive> = presentation.kind === "arrow"
    ? [{
      fill: presentation.color,
      kind: "polygon",
      points: getArrowPoints(presentation.direction),
    }]
    : presentation.variant === "rimmed"
      ? [
        {
          cornerRadius: 1,
          fill: "#fff",
          height: 14,
          kind: "roundedRect",
          stroke: presentation.outlineColor ?? "#334155",
          strokeWidth: 2,
          width: 14,
          x: 1,
          y: 1,
        },
        {
          centerX: 8,
          centerY: 8,
          fill: presentation.color,
          kind: "circle",
          radius: 4.5,
        },
      ]
      : [{
        centerX: 8,
        centerY: 8,
        fill: presentation.color,
        kind: "circle",
        radius: 7,
        stroke: presentation.outlineColor ?? "#334155",
        strokeWidth: 1,
      }];

  return {
    ...presentation,
    primitives,
    viewBoxSize: CONDITIONAL_FORMAT_ICON_VIEW_BOX_SIZE,
  };
}

function getArrowPoints(
  direction: ConditionalFormatIconPresentation["direction"],
): ReadonlyArray<readonly [number, number]> {
  if (direction === "up") return ARROW_UP_POINTS;
  return ARROW_UP_POINTS.map(([x, y]) => direction === "right"
    ? [CONDITIONAL_FORMAT_ICON_VIEW_BOX_SIZE - y, x] as const
    : [
      CONDITIONAL_FORMAT_ICON_VIEW_BOX_SIZE - x,
      CONDITIONAL_FORMAT_ICON_VIEW_BOX_SIZE - y,
    ] as const);
}
