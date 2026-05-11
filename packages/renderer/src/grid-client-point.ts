export interface GridClientRect {
  left: number;
  top: number;
}

export interface GridClientPointHost {
  getBoundingClientRect: () => GridClientRect;
  scrollLeft: number;
  scrollTop: number;
}

export interface GridClientPoint {
  x: number;
  y: number;
}

export interface GridViewportScrollSnapshot {
  scrollLeft: number;
  scrollTop: number;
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
  grid: GridClientPointHost,
): GridViewportScrollSnapshot {
  return {
    scrollLeft: grid.scrollLeft,
    scrollTop: grid.scrollTop,
  };
}
