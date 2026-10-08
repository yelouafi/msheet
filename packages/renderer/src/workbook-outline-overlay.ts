import {getWorkbookOutlineReadModel, type WorkbookSessionSnapshot} from "@msheet/session/runtime";
import type {GridLayoutMetrics} from "@msheet/grid-layout";
import type {GridRenderTransaction} from "./transaction";
import {createGridOutlineControlsViewModel} from "./outline-controls-view-model";

/** Reuse pane-aware outline geometry, binding only captured session descriptors.
 * These rectangles use grid-root coordinates because gutters sit outside the body. */
export function createWorkbookOutlineOverlay(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics, transaction: GridRenderTransaction) {
  const readModel = getWorkbookOutlineReadModel(snapshot);
  const [rows, columns] = readModel.axes;
  const model = createGridOutlineControlsViewModel({layout, renderTransaction: transaction,
    source: {rowGroups: rows.groups, columnGroups: columns.groups}});
  const groups = new Map(readModel.axes.flatMap(axis => axis.groups.map(group => [`${axis.axis}:${group.id}`, group] as const)));
  const levels = new Map(readModel.axes.flatMap(axis => axis.levels.map(level => [`${axis.axis}:${level.level}`, level] as const)));
  const absolute = (rect: {left: number; top: number; width: number; height: number}) =>
    ({...rect, left: rect.left + transaction.sheetSurfaceRect.left, top: rect.top + transaction.sheetSurfaceRect.top});
  return {
    brackets: model.brackets.map(bracket => ({...bracket, segments: bracket.segments.map(absolute)})),
    controls: model.controls.flatMap(control => {
      const group = groups.get(`${control.axis}:${control.groupId}`);
      return group ? [{...control, rect: absolute(control.rect), enabled: group.enabled, command: group.command,
        startLabel: group.startLabel, endLabel: group.endLabel}] : [];
    }),
    levelControls: model.levelControls.flatMap(control => {
      const level = levels.get(`${control.axis}:${control.level}`);
      return level ? [{...control, rect: absolute(control.rect), enabled: level.enabled, command: level.command}] : [];
    }),
  };
}
export type WorkbookOutlineOverlayViewModel = ReturnType<typeof createWorkbookOutlineOverlay>;
