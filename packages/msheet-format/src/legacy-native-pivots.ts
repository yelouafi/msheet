import {ownData} from "@msheet/core/owned-data";
import {NativeWorkbookFormatError} from "./native-envelope";

/** Legacy native files retain Pivot definitions, not calculated captures. Keep
 * identities/references intact and explicitly request report initialization. */
export function mapLegacyNativePivots(sourcesInput: unknown, tablesInput: unknown) {
  const fail = (message: string): never => {throw new NativeWorkbookFormatError("invalid-document", message);};
  const record = (input: unknown): Record<string, unknown> => {
    if (!input || typeof input !== "object" || Array.isArray(input)) return fail("Invalid legacy Pivot record.");
    return input as Record<string, unknown>;
  };
  const sources = record(ownData(sourcesInput)), tables = record(ownData(tablesInput));
  const pivotSources: Record<string, unknown> = Object.create(null), pivotTables: Record<string, unknown> = Object.create(null);
  for (const [id, input] of Object.entries(sources)) {
    const source = record(input);
    if (!id || source.id !== id || source.kind !== "range" && source.kind !== "table") return fail("Invalid legacy Pivot source identity.");
    pivotSources[id] = {...source, refreshPolicy: source.refreshPolicy === undefined ? "manual" : source.refreshPolicy};
  }
  for (const [id, input] of Object.entries(tables)) {
    const table = record(input);
    if (!id || table.id !== id || Object.keys(table).some(key => !["id", "name", "sourceId", "sheetId", "anchor", "definition", "resultRevision"].includes(key)))
      return fail("Invalid legacy Pivot owner.");
    if (typeof table.resultRevision !== "number" || !Number.isSafeInteger(table.resultRevision) || table.resultRevision < 0)
      return fail("Invalid legacy Pivot result revision.");
    if (typeof table.sourceId !== "string" || !Object.hasOwn(pivotSources, table.sourceId)) return fail("Missing legacy Pivot source.");
    const definition = record(table.definition);
    if (definition.schemaVersion !== 6) throw new NativeWorkbookFormatError("unsupported-version", "Unsupported legacy Pivot definition version.");
    const {schemaVersion: _version, ...authoredDefinition} = definition;
    const {resultRevision: _revision, definition: _definition, ...owner} = table;
    pivotTables[id] = {...owner, definition: authoredDefinition};
  }
  return ownData({pivotSources, pivotTables, retainedPivots: {}, rebuildPivots: Object.keys(pivotTables)});
}
