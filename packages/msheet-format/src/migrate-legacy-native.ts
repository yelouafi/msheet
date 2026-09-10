import {createWorkbookRuntime, importWorkbookRuntime, type WorkbookLoadOptions} from "@msheet/workbook-runtime";
import {mapLegacyNativeWorkbook} from "./legacy-native-workbook";
import {mapLegacyNativePivots} from "./legacy-native-pivots";
import {NativeWorkbookFormatError} from "./native-envelope";

export function migrateLegacyNativeDocument(input: unknown, options: WorkbookLoadOptions, maxCells: number) {
  try {
    const defaults = createWorkbookRuntime(options, () => {}).snapshot().document();
    const mapped = mapLegacyNativeWorkbook(input, defaults, maxCells);
    const pivots = mapLegacyNativePivots(mapped.legacyPivotSources, mapped.legacyPivotTables);
    const imported = importWorkbookRuntime({authored: {...mapped.document, pivotSources: pivots.pivotSources, pivotTables: pivots.pivotTables},
      retainedPivots: pivots.retainedPivots, rebuildPivots: pivots.rebuildPivots, reconcileTables: Object.keys(mapped.document.tables),
      evaluation: {time: Date.now(), randomSeed: Math.floor(Math.random() * 4294967296)}}, options, () => {});
    if (imported.status !== "loaded") throw new NativeWorkbookFormatError("invalid-document", imported.message);
    return imported.runtime.snapshot().document();
  } catch (error) {
    if (error instanceof NativeWorkbookFormatError) throw error;
    if (error instanceof TypeError || error instanceof RangeError) throw new NativeWorkbookFormatError("invalid-document", error.message);
    throw error;
  }
}
