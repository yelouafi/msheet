import type { GridViewportScrollSnapshot } from "./grid-client-point";

export interface GridViewportState {
  scrollLeft: number;
  scrollTop: number;
  width: number;
  height: number;
}

export interface GridViewportSizeSnapshot {
  width: number;
  height: number;
}

export function createGridViewportState(): GridViewportState {
  return {
    scrollLeft: 0,
    scrollTop: 0,
    width: 0,
    height: 0,
  };
}

export function updateGridViewportScroll(
  current: GridViewportState,
  scroll: GridViewportScrollSnapshot,
): GridViewportState {
  if (
    current.scrollLeft === scroll.scrollLeft &&
    current.scrollTop === scroll.scrollTop
  ) {
    return current;
  }

  return {
    ...current,
    scrollLeft: scroll.scrollLeft,
    scrollTop: scroll.scrollTop,
  };
}

export function updateGridViewportSize(
  current: GridViewportState,
  size: GridViewportSizeSnapshot,
): GridViewportState {
  if (
    current.width === size.width &&
    current.height === size.height
  ) {
    return current;
  }

  return {
    ...current,
    width: size.width,
    height: size.height,
  };
}
