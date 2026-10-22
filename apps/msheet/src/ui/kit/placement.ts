/**
 * Placement for popovers and menus (docs/ui-shell.md, "Reusable building blocks"): pure functions over viewport
 * rectangles, so they are unit-tested with literal coordinates. Grid anchors still come from renderer view models; a
 * point anchor is a zero-size rectangle.
 */
export interface PlacementRect {readonly left: number; readonly top: number; readonly right: number; readonly bottom: number}
export interface PlacementSize {readonly width: number; readonly height: number}
export type PlacementSide = "bottom" | "top";
export type PlacementAlign = "start" | "end";

export interface AnchoredPlacementInput {
  anchor: PlacementRect;
  /** The content's natural size. */
  size: PlacementSize;
  viewport: PlacementSize;
  /** Preferred side; it flips when the content does not fit there and the other side has more room. Default bottom. */
  side?: PlacementSide;
  /** `start` lines up the left edges, `end` the right edges. Default start. */
  align?: PlacementAlign;
  /** Distance from the anchor. Default 4. */
  gap?: number;
  /** Margin kept from the viewport edges. Default 8. */
  padding?: number;
  /** Default true. False keeps `side` even when the content does not fit there (a surface that must not jump sides while it updates). */
  flip?: boolean;
}

export interface AnchoredPlacement {left: number; top: number; side: PlacementSide; /** Room on the chosen side; the content scrolls past it. */ maxHeight: number}

const clamp = (value: number, min: number, max: number) => Math.min(Math.max(min, max), Math.max(min, value));

/** Places content below or above an anchor, flipping at the viewport edge and clamping horizontally. */
export function placeAnchored({anchor, size, viewport, side = "bottom", align = "start", gap = 4, padding = 8, flip = true}: AnchoredPlacementInput): AnchoredPlacement {
  const room = {bottom: viewport.height - padding - anchor.bottom - gap, top: anchor.top - gap - padding};
  const other: PlacementSide = side === "bottom" ? "top" : "bottom";
  const chosen = flip && size.height > room[side] && room[other] > room[side] ? other : side;
  const maxHeight = Math.max(0, room[chosen]), height = Math.min(size.height, maxHeight);
  const top = chosen === "bottom" ? anchor.bottom + gap : anchor.top - gap - height;
  const left = clamp(align === "start" ? anchor.left : anchor.right - size.width, padding, viewport.width - size.width - padding);
  return {left, top, side: chosen, maxHeight};
}

export interface SubmenuPlacementInput {
  trigger: PlacementRect;
  size: PlacementSize;
  viewport: PlacementSize;
  /** How far the submenu overlaps its parent menu. Default 6. */
  overlap?: number;
  /** How far the submenu starts above the trigger, so its first item lines up. Default 4. */
  offset?: number;
  padding?: number;
}

/** Places a submenu to the right of its trigger, or to the left when it does not fit, clamped into the viewport. */
export function placeSubmenu({trigger, size, viewport, overlap = 6, offset = 4, padding = 8}: SubmenuPlacementInput): {left: number; top: number; side: "right" | "left"} {
  const side = trigger.right + size.width <= viewport.width - padding ? "right" : "left";
  return {
    left: clamp(side === "right" ? trigger.right - overlap : trigger.left - size.width + overlap, padding, viewport.width - size.width - padding),
    top: clamp(trigger.top - offset, padding, viewport.height - size.height - padding),
    side,
  };
}
