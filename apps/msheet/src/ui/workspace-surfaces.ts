import type {ComponentProps} from "react";
import {createLazySurface, type LazySurface} from "./kit/lazy-surface";
import {retryChunkUrl} from "./lazy-chunk";
import type * as Surfaces from "./workspace-lazy-surfaces";

/** A surface exported by the lazy barrel (workspace-lazy-surfaces.ts). */
export type WorkspaceSurfaceName = keyof typeof Surfaces;
type SurfaceProps<K extends WorkspaceSurfaceName> = ComponentProps<(typeof Surfaces)[K]>;
/** A lazy surface that loads the barrel export it is named after. */
export type WorkspaceSurface<K extends WorkspaceSurfaceName> = LazySurface<SurfaceProps<K>> & {readonly name: K};

/**
 * The surface barrel. After a failed load the production build imports it under a new URL (lazy-chunk.ts). Its
 * dependencies are chunks the workspace already loaded before the grid was usable (scripts/check-build-budgets.mjs
 * checks this), so the failed fetch can only be the barrel's own.
 */
let loadedBarrel: Promise<typeof Surfaces> | undefined;
function loadBarrel(failures: number): Promise<typeof Surfaces> {
  // Once one load succeeded, every surface uses that module (a retry URL that loaded, not the failed original).
  if (loadedBarrel) return loadedBarrel;
  const loading: Promise<typeof Surfaces> = failures === 0 || import.meta.env.DEV ? import("./workspace-lazy-surfaces")
    : import(/* @vite-ignore */ retryChunkUrl("__msheet_lazy_chunk__src/ui/workspace-lazy-surfaces.ts__", import.meta.url));
  // The chunk holds every surface: mark them all loaded, so the next one opened renders at once.
  return loading.then(module => {
    loadedBarrel ??= loading;
    void preloadWorkspaceSurfaces().catch(() => {});
    return module;
  });
}

function surface<K extends WorkspaceSurfaceName>(name: K): WorkspaceSurface<K> {
  // One barrel for every surface: they share one chunk.
  const lazy = createLazySurface<SurfaceProps<K>>(failures => loadBarrel(failures).then(module => module[name] as never));
  return {...lazy, name};
}

/**
 * Every barrel export, under its own name: adding an export without an entry here, or an entry loading another
 * export, does not type-check.
 */
export const workspaceSurfaces: {readonly [K in WorkspaceSurfaceName]: WorkspaceSurface<K>} = {
  WorkbookChartEditorPanel: surface("WorkbookChartEditorPanel"),
  WorkbookColorThemeDialog: surface("WorkbookColorThemeDialog"),
  WorkbookConditionalFormatPanel: surface("WorkbookConditionalFormatPanel"),
  WorkbookCreatePivotDialog: surface("WorkbookCreatePivotDialog"),
  WorkbookFileChangedDialog: surface("WorkbookFileChangedDialog"),
  WorkbookFillSeriesDialog: surface("WorkbookFillSeriesDialog"),
  WorkbookReopenDialog: surface("WorkbookReopenDialog"),
  WorkbookSaveAsDialog: surface("WorkbookSaveAsDialog"),
  WorkbookLibraryDialog: surface("WorkbookLibraryDialog"),
  WorkbookNoteDialog: surface("WorkbookNoteDialog"),
  WorkbookPasteSpecialDialog: surface("WorkbookPasteSpecialDialog"),
  WorkbookPivotTablePanel: surface("WorkbookPivotTablePanel"),
  WorkbookPrintPreview: surface("WorkbookPrintPreview"),
  WorkbookProtectionDialog: surface("WorkbookProtectionDialog"),
  WorkbookRemoveDuplicatesDialog: surface("WorkbookRemoveDuplicatesDialog"),
  WorkbookSettingsDialog: surface("WorkbookSettingsDialog"),
  WorkbookSlicerEditorPanel: surface("WorkbookSlicerEditorPanel"),
  WorkbookTableDesignPanel: surface("WorkbookTableDesignPanel"),
  WorkbookTextToColumnsDialog: surface("WorkbookTextToColumnsDialog"),
  WorkbookVersionHistoryDialog: surface("WorkbookVersionHistoryDialog"),
};

/** Loads every registered surface; it rejects when the barrel fails to load. */
export function preloadWorkspaceSurfaces(): Promise<void> {
  return Promise.all(Object.values(workspaceSurfaces).map(entry => entry.preload())).then(() => {});
}

/**
 * Preloads the surfaces once the browser is idle after the grid is usable, so a first open normally renders at once.
 * A failure stays silent here: the surface's own slot reports it when opened. Returns a cancel function.
 */
export function scheduleWorkspaceSurfacePreload(preload: () => Promise<unknown> = preloadWorkspaceSurfaces): () => void {
  const run = () => {preload().catch(() => {});};
  if (typeof window.requestIdleCallback === "function") {
    const id = window.requestIdleCallback(run, {timeout: 5_000});
    return () => window.cancelIdleCallback(id);
  }
  // WebKit has no requestIdleCallback: wait a second after the grid is usable.
  const id = window.setTimeout(run, 1_000);
  return () => window.clearTimeout(id);
}
