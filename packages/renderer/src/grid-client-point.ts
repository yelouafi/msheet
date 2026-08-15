export interface GridClientRect {
  left: number;
  top: number;
}

export interface GridViewportScrollHost {
  scrollLeft: number;
  scrollTop: number;
}

export interface GridClientPointHost extends GridViewportScrollHost {
  getBoundingClientRect: () => GridClientRect;
}

export interface GridClientPoint {
  x: number;
  y: number;
}

export interface GridViewportScrollSnapshot {
  scrollLeft: number;
  scrollTop: number;
}

export interface GridVirtualScrollViewport {
  scrollLeft: number;
  scrollTop: number;
}

export interface GridClientRectHost {
  getBoundingClientRect: () => GridClientRect;
}

export function createGridVirtualScrollPointHost(
  grid: GridClientRectHost | null,
  viewport: GridVirtualScrollViewport,
): GridClientPointHost | null {
  if (!grid) return null;

  return {
    getBoundingClientRect: () => grid.getBoundingClientRect(),
    scrollLeft: viewport.scrollLeft,
    scrollTop: viewport.scrollTop,
  };
}

export function getGridClientPoint(
  grid: GridClientPointHost,
  clientX: number,
  clientY: number,
): GridClientPoint {
  const rect = grid.getBoundingClientRect();
  return {
    x: clientX - rect.left,
    y: clientY - rect.top,
  };
}

export function getGridClientX(grid: GridClientPointHost, clientX: number): number {
  return clientX - grid.getBoundingClientRect().left;
}

export function getGridClientY(grid: GridClientPointHost, clientY: number): number {
  return clientY - grid.getBoundingClientRect().top;
}

export function getGridViewportScrollSnapshot(
  grid: GridViewportScrollHost,
): GridViewportScrollSnapshot {
  return {
    scrollLeft: grid.scrollLeft,
    scrollTop: grid.scrollTop,
  };
}
