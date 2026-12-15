import {readSheetFilteredRows} from "@msheet/workbook-runtime";
import type {WorkbookLoadOptions, WorkbookSnapshot} from "@msheet/workbook-runtime";

export type CorpusIntents = Readonly<Record<string, Readonly<Record<string, string>>>>;
export function corpusAddress(row: number, col: number): string {
  let letters = "";
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + (n - 1) % 26) + letters;
  return `${letters}${row + 1}`;
}

/** Preserve encoder key order: a format-only ordering change must remain visible. */
export function corpusJson(value: unknown): string {return JSON.stringify(value, null, 2) + "\n";}

function withoutDisplayFormat<T extends {readonly displayFormat?: string}>(value: T) {
  const {displayFormat: _displayFormat, ...semantic} = value;
  return semantic;
}
function withoutStyle<T extends {readonly style?: unknown}>(value: T) {
  const {style: _style, ...semantic} = value;
  return semantic;
}

/** Presentation-only metadata has no calculation stamp. Preserve all result data. */
export function semanticCorpusProjection(projection: ReturnType<typeof projectRawCorpus>) {
  return {...projection, pivots: Object.fromEntries(Object.entries(projection.pivots).map(([id, pivot]) => [id, {
    ...pivot,
    definition: {...withoutStyle(pivot.definition), measures: pivot.definition.measures.map(withoutDisplayFormat)},
    definitionSnapshot: {...withoutStyle(pivot.definitionSnapshot), measures: pivot.definitionSnapshot.measures.map(withoutDisplayFormat)},
    fields: pivot.fields.map(withoutDisplayFormat),
    result: {...pivot.result, measures: pivot.result.measures.map(withoutDisplayFormat)},
    layout: {...pivot.layout, cells: pivot.layout.cells.map(withoutDisplayFormat)},
    sourceSnapshot: {...pivot.sourceSnapshot, fields: pivot.sourceSnapshot.fields.map(withoutDisplayFormat)},
  }]))};
}

/** Only public reads; no wire-format fields or runtime implementation state. */
function projectRawCorpus(snapshot: WorkbookSnapshot, options: WorkbookLoadOptions, intents: CorpusIntents) {
  const document = snapshot.document();
  const sheets = Object.fromEntries(snapshot.sheets.map(sheet => {
    const coordinates = new Map<string, {row: number; col: number}>();
    for (const entry of [...document.sheets[sheet.id].cells, ...document.results.cells[sheet.id]])
      coordinates.set(corpusAddress(entry.row, entry.col), entry);
    // Pivot results are not ordinary document result cells.
    for (const pivot of Object.values(document.pivotTables)) if (pivot.sheetId === sheet.id)
      for (const entry of document.results.pivots[pivot.id].layout.cells) {
        const coord = {row: pivot.anchor.row + entry.offset.row, col: pivot.anchor.col + entry.offset.col};
        coordinates.set(corpusAddress(coord.row, coord.col), coord);
      }
    const evaluations = new Map(document.results.formulaEvaluations[sheet.id].map(entry => [corpusAddress(entry.row, entry.col), entry.data]));
    const cells = Object.fromEntries([...coordinates.values()].sort((a, b) => a.row - b.row || a.col - b.col).map(coord => {
      const address = corpusAddress(coord.row, coord.col), cell = snapshot.cell(sheet.id, coord), evaluation = evaluations.get(address);
      const intent = intents[sheet.id]?.[address];
      if (!intent) throw new Error(`Missing corpus intent: ${sheet.id}!${address}`);
      return [address, {input: cell?.input ?? null, value: cell?.value ?? null, spill: cell?.spill ?? null,
        ...(evaluation ? {time: evaluation.time, randomSeed: evaluation.randomSeed} : {}), intent}];
    }));
    return [sheet.id, {name: sheet.name, cells, filteredRows: readSheetFilteredRows(document, sheet.id)}];
  }));
  return {calculationSemantics: document.results.evaluation.calculationSemantics,
    limits: options.calculationLimits ?? {}, sheets, pivots: document.results.pivots};
}
export function projectCorpus(snapshot: WorkbookSnapshot, options: WorkbookLoadOptions, intents: CorpusIntents) {
  return semanticCorpusProjection(projectRawCorpus(snapshot, options, intents));
}
export type CorpusProjection = ReturnType<typeof projectCorpus>;
