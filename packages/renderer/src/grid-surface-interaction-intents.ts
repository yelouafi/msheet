import type { SelectionState } from "@msheet/core/types";
import { createGridInteractionController } from "./grid-interaction-controller";
import type {
  GridCellPointResolver,
  GridSurfaceInteractionResolver,
} from "./grid-surface-interaction-resolver";

const gridInteractionController = createGridInteractionController();

export interface GridSurfacePointInput {
  clientX: number;
  clientY: number;
}

export interface GridSurfaceResolverPointInput extends GridSurfacePointInput {
  interactionResolver: GridSurfaceInteractionResolver;
}

export interface GridSurfaceHeaderMouseDownInput extends GridSurfaceResolverPointInput {
  additive: boolean;
  shift: boolean;
}

export interface GridSurfaceTableSelectionInput extends GridSurfaceResolverPointInput {
  formulaMode: boolean;
}

export interface GridSurfaceTableSelectionPointerDownInput extends GridSurfaceTableSelectionInput {
  detail: number;
  selection: SelectionState;
}

export interface GridSurfaceBodyContextMenuInput extends GridSurfacePointInput {
  cols: number;
  getCellFromPoint: GridCellPointResolver;
  rows: number;
  selection: SelectionState;
}

export function resolveGridSurfaceBodyOverlayCursor({
  clientX,
  clientY,
  interactionResolver,
}: GridSurfaceResolverPointInput): string | null {
  return gridInteractionController.resolveBodyOverlayCursor(
    interactionResolver.getBodyOverlayHit(clientX, clientY),
  );
}

export function resolveGridSurfaceBodyOverlayPointerDownIntent({
  clientX,
  clientY,
  interactionResolver,
}: GridSurfaceResolverPointInput) {
  return gridInteractionController.resolveBodyOverlayPointerDownIntent(
    interactionResolver.getBodyOverlayHit(clientX, clientY),
  );
}

export function resolveGridSurfaceTableSelectionHit({
  clientX,
  clientY,
  formulaMode,
  interactionResolver,
}: GridSurfaceTableSelectionInput) {
  return formulaMode
    ? null
    : interactionResolver.getTableSelectionHit(clientX, clientY, 1);
}

export function isGridSurfaceTableSelectionEvent(input: GridSurfaceTableSelectionInput): boolean {
  return Boolean(resolveGridSurfaceTableSelectionHit(input));
}

export function resolveGridSurfaceTableSelectionCursor(input: GridSurfaceTableSelectionInput): string | null {
  return gridInteractionController.resolveTableSelectionCursor(
    resolveGridSurfaceTableSelectionHit(input),
  );
}

export function resolveGridSurfaceTableSelectionPointerDownIntent({
  clientX,
  clientY,
  detail,
  formulaMode,
  interactionResolver,
  selection,
}: GridSurfaceTableSelectionPointerDownInput) {
  const dataHit = resolveGridSurfaceTableSelectionHit({
    clientX,
    clientY,
    formulaMode,
    interactionResolver,
  });
  if (!dataHit) return null;

  const fullHit = gridInteractionController.shouldResolveFullTableSelectionHit(dataHit)
    ? interactionResolver.getTableSelectionHit(clientX, clientY, 2)
    : null;
  return gridInteractionController.resolveTableSelectionPointerDownIntent({
    dataHit,
    detail,
    fullHit,
    selection,
  });
}

export function resolveGridSurfaceHeaderCursor({
  clientX,
  clientY,
  interactionResolver,
}: GridSurfaceResolverPointInput): string | null {
  return gridInteractionController.resolveHeaderCursor(
    interactionResolver.getHeaderHit(clientX, clientY),
  );
}

export function resolveGridSurfaceHeaderMouseDownIntent({
  additive,
  clientX,
  clientY,
  interactionResolver,
  shift,
}: GridSurfaceHeaderMouseDownInput) {
  const hit = interactionResolver.getHeaderHit(clientX, clientY);
  if (!hit) return null;

  return gridInteractionController.resolveHeaderMouseDownIntent({
    additive,
    hit,
    shift,
  });
}

export function resolveGridSurfaceHeaderDoubleClickIntent({
  clientX,
  clientY,
  interactionResolver,
}: GridSurfaceResolverPointInput) {
  return gridInteractionController.resolveHeaderDoubleClickIntent(
    interactionResolver.getHeaderHit(clientX, clientY),
  );
}

export function resolveGridSurfaceHeaderContextMenuIntent({
  clientX,
  clientY,
  interactionResolver,
}: GridSurfaceResolverPointInput) {
  return gridInteractionController.resolveHeaderContextMenuIntent(
    interactionResolver.getHeaderHit(clientX, clientY),
  );
}

export function resolveGridSurfaceBodyContextMenuTarget({
  clientX,
  clientY,
  cols,
  getCellFromPoint,
  rows,
  selection,
}: GridSurfaceBodyContextMenuInput) {
  const coord = getCellFromPoint(clientX, clientY);
  if (!coord) return null;

  return gridInteractionController.resolveBodyContextMenuTarget({
    cols,
    coord,
    rows,
    selection,
  });
}
