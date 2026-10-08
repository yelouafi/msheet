import { describe, expect, it } from "vitest";
import { getConditionalFormatIconViewModel } from "../conditional-format-icon";

describe("conditional-format icon view model", () => {
  it("owns the normalized geometry for every arrow direction", () => {
    const arrows = ([0, 1, 2] as const).map((iconIndex) =>
      getConditionalFormatIconViewModel({
        iconIndex,
        iconSet: "3Arrows",
        showValue: true,
      })
    );

    expect(arrows.map(({ color, direction }) => ({ color, direction }))).toEqual([
      { color: "#dc2626", direction: "down" },
      { color: "#eab308", direction: "right" },
      { color: "#16a34a", direction: "up" },
    ]);
    expect(arrows.map((arrow) => arrow.primitives)).toEqual([
      [{
        fill: "#dc2626",
        kind: "polygon",
        points: [[8, 15], [2, 9], [6, 9], [6, 1], [10, 1], [10, 9], [14, 9]],
      }],
      [{
        fill: "#eab308",
        kind: "polygon",
        points: [[15, 8], [9, 14], [9, 10], [1, 10], [1, 6], [9, 6], [9, 2]],
      }],
      [{
        fill: "#16a34a",
        kind: "polygon",
        points: [[8, 1], [14, 7], [10, 7], [10, 15], [6, 15], [6, 7], [2, 7]],
      }],
    ]);
  });

  it("owns the normalized geometry for both traffic-light variants", () => {
    const rimmed = getConditionalFormatIconViewModel({
      iconIndex: 2,
      iconSet: "3TrafficLights2",
      showValue: true,
    });
    const unrimmed = getConditionalFormatIconViewModel({
      iconIndex: 0,
      iconSet: "3TrafficLights1",
      showValue: true,
    });

    expect(rimmed.primitives).toEqual([
      {
        cornerRadius: 1,
        fill: "#fff",
        height: 14,
        kind: "roundedRect",
        stroke: "#475569",
        strokeWidth: 2,
        width: 14,
        x: 1,
        y: 1,
      },
      {
        centerX: 8,
        centerY: 8,
        fill: "#16a34a",
        kind: "circle",
        radius: 4.5,
      },
    ]);
    expect(unrimmed.primitives).toEqual([{
      centerX: 8,
      centerY: 8,
      fill: "#dc2626",
      kind: "circle",
      radius: 7,
      stroke: "#334155",
      strokeWidth: 1,
    }]);
  });
});
