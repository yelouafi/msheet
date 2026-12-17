import {packCellKey, type CellKey} from "@msheet/core/cell-address";
import { getWorkbookCellReadModel, getWorkbookCellReadModels, type WorkbookCellReadModel, type WorkbookSessionSnapshot } from "@msheet/session/runtime";
import type { GridLayoutMetrics, GridWindow } from "@msheet/grid-layout";
import { buildCanvasCellModelsForWindow, createCanvasCellSourceProvider } from "./sheet-canvas-cell-model";
import { getCanvasCellWrapStyle } from "./sheet-canvas-cell-style";
import { getCanvasOverflowTextClipRectForReader } from "./sheet-canvas-overflow-clip";
import {CENTER_ACROSS_SELECTION_COLUMN_CAP, createCenterAcrossSelectionRunResolver, plainCenter} from "./center-across-selection";
import { DEFAULT_HYPERLINK_TEXT_COLOR } from "./hyperlink-style";

export interface WorkbookCanvasCellSourceOptions {
  readonly sheetId?: string;
  readonly scale?: number;
  readonly showFormulas?: boolean;
}

const scopes = new WeakMap<object, Map<string, object>>();

function canvasContentScope(snapshot: WorkbookSessionSnapshot, sheetId: string, scale: number, showFormulas: boolean) {
  let variants = scopes.get(snapshot.workbook.contentIdentity);
  if (!variants) {variants = new Map(); scopes.set(snapshot.workbook.contentIdentity, variants);}
  const editing = snapshot.editing?.sheetId === sheetId ? snapshot.editing.cell : null;
  const key = JSON.stringify([sheetId, scale, showFormulas, editing?.row, editing?.col]);
  let scope = variants.get(key);
  if (scope) {variants.delete(key); variants.set(key, scope);}
  else {
    // Keep only the most recently used few scale/editing variants per content version.
    if (variants.size >= 4) variants.delete(variants.keys().next().value!);
    scope = {}; variants.set(key, scope);
  }
  return scope;
}

export function buildWorkbookCanvasCells(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics, window: GridWindow, options: WorkbookCanvasCellSourceOptions = {}) {
  const sheetId = options.sheetId ?? snapshot.activeSheetId;
  return buildCanvasCellModelsForWindow({...createWorkbookCanvasCellSource(snapshot, layout, options), layout, window,
    tables: Object.values(snapshot.workbook.tables).filter(table => table.sheetId === sheetId)});
}

/** Canvas projection of a captured session; no legacy workbook or cell codec. */
export function createWorkbookCanvasCellSource(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics, options: WorkbookCanvasCellSourceOptions = {}) {
  const sheetId = options.sheetId ?? snapshot.activeSheetId, sheet = snapshot.workbook.sheet(sheetId);
  const scale = options.scale ?? 1;
  const showFormulas = options.showFormulas ?? false;
  if (!Number.isFinite(scale) || scale <= 0) throw new RangeError("Canvas scale must be positive and finite.");
  if (layout.rowBoundaries.length !== sheet.rows + 1 || layout.columnBoundaries.length !== sheet.columns + 1)
    throw new RangeError("Canvas layout must match its worksheet dimensions.");
  const cache = new Map<CellKey, WorkbookCellReadModel>();
  const retain = (model: WorkbookCellReadModel) => {
    if (cache.size >= 20_000) cache.clear();
    cache.set(packCellKey(model.coord.row, model.coord.col), model);
    return model;
  };
  const readCell = (row: number, col: number) => cache.get(packCellKey(row, col))
    ?? retain(getWorkbookCellReadModel(snapshot, {row, col}, sheetId));
  let scanColumnStart = 0;
  const runs = createCenterAcrossSelectionRunResolver({columnBoundaries: layout.columnBoundaries,
    readCell: (row, col) => {
      // Scan in bounded batches: single-cell session reads independently
      // derive effective formatting, which is costly for many empty rows.
      if (!cache.has(packCellKey(row, col))) {
        const backwards = col < scanColumnStart;
        const start = backwards ? Math.max(0, col - CENTER_ACROSS_SELECTION_COLUMN_CAP + 1) : col;
        const end = backwards ? col : Math.min(sheet.columns - 1, col + CENTER_ACROSS_SELECTION_COLUMN_CAP - 1);
        for (const model of getWorkbookCellReadModels(snapshot, {
          topLeft: {row, col: start}, bottomRight: {row, col: end},
        }, sheetId)) retain(model);
      }
      const model = readCell(row, col);
      return {centerAcrossSelection: model.centerAcrossSelection, hasContent: model.hasContent, isMerged: model.isMerged,
        plainCenter: plainCenter(model.cell?.format)};
    },
  });
  const display = (model: WorkbookCellReadModel) => model.isEditing || model.hidden || model.checkbox && model.checkbox.state !== "invalid" ? {text: ""}
    : showFormulas && /^[=+]/.test(model.cell?.input.trimStart() ?? "") ? {text: model.cell!.input} : model.display;
  const scope = canvasContentScope(snapshot, sheetId, scale, showFormulas);
  const provider = createCanvasCellSourceProvider({layout, scale, cacheScope: scope, renderKey: scope,
    reader: {
      createReadContext: () => undefined,
      getCellReadModel: readCell,
      getCellReadModels: bounds => {
        scanColumnStart = bounds.topLeft.col;
        // Run resolution includes one neighbour on each side of the window.
        // Keep those neighbours in the same batch so neither direction starts
        // another full scan batch for a single missing cell.
        const scanModels = getWorkbookCellReadModels(snapshot, {
          topLeft: {...bounds.topLeft, col: Math.max(0, bounds.topLeft.col - 1)},
          bottomRight: {...bounds.bottomRight, col: Math.min(sheet.columns - 1, bounds.bottomRight.col + 1)},
        }, sheetId);
        for (const model of scanModels) retain(model);
        const models = scanModels.filter(model => model.bounds.topLeft.col <= bounds.bottomRight.col
          && model.bounds.bottomRight.col >= bounds.topLeft.col
          && model.bounds.topLeft.row <= bounds.bottomRight.row && model.bounds.bottomRight.row >= bounds.topLeft.row);
        const expanded = [...models];
        const present = new Set(models.map(model => packCellKey(model.anchor.row, model.anchor.col)));
        for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row++) {
          const rowRuns = runs.resolveRow(row, Math.max(0, bounds.topLeft.col - 1), Math.min(sheet.columns - 1, bounds.bottomRight.col + 1));
          for (const run of rowRuns) {
            if (run.endCol < bounds.topLeft.col || run.ownerCol > bounds.bottomRight.col) continue;
            // A sheet-level run may cross a freeze line, but text belongs only
            // to its owner's pane. Blocking remains sheet-level in every pane.
            if (run.ownerCol < sheet.frozenColumns && bounds.topLeft.col >= sheet.frozenColumns) continue;
            const key = packCellKey(row, run.ownerCol);
            if (!present.has(key)) {expanded.push(readCell(row, run.ownerCol)); present.add(key);}
          }
        }
        return expanded;
      },
    },
    resolveDisplay: display,
    resolveTextAlign: model => model.textAlign,
    resolveTextColorOverride: model => model.textColor || ((model.cell?.hyperlink || model.cell?.formulaHyperlinkTarget!==undefined) ? DEFAULT_HYPERLINK_TEXT_COLOR : null),
    resolveTextClipRect: ({model, rect, resolveCellReadModel, window}) => {
      runs.ensureRow(model.anchor.row, Math.max(0, (window?.colStart ?? model.anchor.col) - 1),
        Math.min(sheet.columns - 1, (window?.colEnd ?? model.anchor.col) + 1));
      const run = runs.ownerRun(model.anchor.row, model.anchor.col);
      return getCanvasOverflowTextClipRectForReader({
        bounds: run ? {topLeft: model.anchor, bottomRight: {row: run.row, col: run.endCol}} : model.bounds,
        layout, rect: run ?? rect, resolveCellReadModel, window, textAlign: model.textAlign, wrapStyle: getCanvasCellWrapStyle(model.cell),
        resolveCellDataBar: cell => cell.cell?.format?.dataBar,
        resolveCellIconSet: cell => cell.cell?.format?.iconSet,
        // Valid checkboxes block through their visible control, and keep today's
        // editing suppression. Invalid checkbox cells use their ordinary content.
        resolveCellHasContent: cell => cell.hasContent && !(cell.checkbox && cell.checkbox.state !== "invalid"),
        resolveCellHidden: cell => cell.hidden,
        resolveCellIsRunFollower: cell => runs.isFollower(cell.coord.row, cell.coord.col),
        resolveCellIsMerged: cell => cell.isMerged,
        resolveCellHasCheckbox: cell => Boolean(cell.checkbox && cell.checkbox.state !== "invalid" && !cell.isEditing && !cell.hidden),
      });
    },
  });
  return {...provider, createSource: (model: WorkbookCellReadModel, rect: Parameters<typeof provider.createSource>[1], window?: GridWindow) => {
    const source = provider.createSource(model, rect, window);
    const run = runs.ownerRun(model.anchor.row, model.anchor.col);
    return source && run ? {...source, textLayoutRect: {...rect, left: run.left, width: run.width},
      centerAcrossRun: {left: run.left, width: run.width}} : source;
  }};
}
