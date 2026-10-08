import {getWorkbookPivotEditorReadModel, type WorkbookPivotEditorCommand} from "./workbook-pivot-editor";
import type {WorkbookPivotFieldArea} from "./workbook-pivot-field-edit";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export type WorkbookPivotFieldDragSource =
  | {readonly kind: "field"; readonly fieldId: string}
  | {readonly kind: "item"; readonly area: WorkbookPivotFieldArea; readonly itemId: string};

/** Captured on pointer down. Positions describe insertion before an existing
 * item (or after the last); session converts these into final field positions. */
export function getWorkbookPivotFieldDragReadModel(snapshot: WorkbookSessionSnapshot, pivotId: string, source: WorkbookPivotFieldDragSource) {
  const editor = getWorkbookPivotEditorReadModel(snapshot, pivotId);
  if (!editor?.enabled || snapshot.formatPainter) return null;
  const field = source.kind === "field" ? editor.fields.find(field => field.id === source.fieldId) : null;
  const sourceArea = source.kind === "item" ? editor.areas.find(area => area.area === source.area) : null;
  const sourceIndex = sourceArea && source.kind === "item" ? sourceArea.items.findIndex(item => item.id === source.itemId) : -1;
  const item = sourceIndex >= 0 ? sourceArea!.items[sourceIndex] : null;
  if (!field && !item) return null;
  return {pivotId, expectedRevision: editor.expectedRevision, areas: editor.areas.map(area => {
    const sameArea = source.kind === "item" && source.area === area.area;
    const base = field ? field.addCommands.find(option => option.area === area.area)?.command
      : sameArea ? item!.removeCommand : item!.moveCommands.find(option => option.area === area.area)?.command;
    return {area: area.area, slots: Array.from({length: area.items.length + 1}, (_, beforeIndex) => {
      const toIndex = sameArea && beforeIndex > sourceIndex ? beforeIndex - 1 : beforeIndex;
      const command: WorkbookPivotEditorCommand | null = !base || sameArea && toIndex === sourceIndex ? null : {
        kind: "session.editPivotField", pivotId, sheetId: editor.sheetId, expectedRevision: editor.expectedRevision,
        edit: source.kind === "field" ? {kind: "add", fieldId: source.fieldId, area: area.area, toIndex}
          : {kind: "move", itemId: source.itemId, fromArea: source.area, toArea: area.area, toIndex},
      };
      return {beforeIndex, command};
    })};
  })};
}
