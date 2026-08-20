import type { CellFormatIconSet } from "@msheet/core/types";

export interface ConditionalFormatIconPresentation {
  color: string;
  kind: "arrow" | "trafficLight";
  direction: "down" | "right" | "up";
  outlineColor?: string;
  variant: "rimmed" | "unrimmed";
}

const ARROW_COLORS = ["#dc2626", "#eab308", "#16a34a"] as const;
const TRAFFIC_LIGHT_COLORS = ["#dc2626", "#eab308", "#16a34a"] as const;
const DIRECTIONS = ["down", "right", "up"] as const;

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
