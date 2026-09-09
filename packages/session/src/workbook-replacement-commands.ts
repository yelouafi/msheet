import {normalizeBounds} from "@msheet/core/bounds";
import type {WorkbookCommand, WorkbookSnapshot} from "@msheet/workbook-runtime";

/** Header edits rewrite references throughout the workbook. Apply them after
 * captured formula replacements so later writes cannot restore old qualifiers. */
export function prepareWorkbookReplacementCommands(workbook: WorkbookSnapshot,
  groups: ReadonlyMap<string, readonly {readonly row: number; readonly col: number; readonly input: string}[]>): WorkbookCommand {
  const ordinary: Extract<WorkbookCommand, {kind: "cells.editMany"}>[] = [], headers: typeof ordinary = [];
  for (const [sheetId, writes] of groups) {
    const tables = Object.values(workbook.tables).filter(table => table.sheetId === sheetId && table.hasHeaders);
    const cellWrites: typeof writes[number][] = [], headerWrites: typeof writes[number][] = [];
    for (const write of writes) {
      const header = tables.some(table => {
        const bounds = normalizeBounds(table.range);
        return write.row === bounds.topLeft.row && write.col >= bounds.topLeft.col && write.col <= bounds.bottomRight.col;
      });
      (header ? headerWrites : cellWrites).push(write);
    }
    if (cellWrites.length) ordinary.push({kind: "cells.editMany", sheetId, writes: cellWrites, expectedRevision: workbook.revision});
    if (headerWrites.length) headers.push({kind: "cells.editMany", sheetId, writes: headerWrites, expectedRevision: workbook.revision});
  }
  return {kind: "workbook.batch", commands: [...ordinary, ...headers]};
}
