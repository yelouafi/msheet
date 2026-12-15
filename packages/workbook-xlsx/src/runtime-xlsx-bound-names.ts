import {getStructuredReferenceOccurrences} from "@msheet/formula-language";
import type {WorkbookSnapshot, WorkbookSerializationReadModel} from "@msheet/workbook-runtime";

type Name = ReturnType<WorkbookSnapshot["document"]>["namedRanges"][string];

/** Explicit, non-current-row table conversion commutes with caller translation.
 * Prove that program shape across every worksheet before accepting the name's
 * displayed template. Sampling existing formula cells would miss future callers.
 * Other histories retain their compatibility diagnostic until represented. */
export function hasUniformBoundNameFormula(snapshot: WorkbookSerializationReadModel, key: string, name: Name): boolean {
  if (!name.formulaBindings?.length || name.refersTo === undefined) return false;
  const sheets = snapshot.sheets, anchor = name.baseCell ?? name.start;
  if (name.formulaBindings.length !== sheets.length) return false;
  let basisFormula: string | undefined, program: string | undefined, result: string | undefined;
  for (const sheet of sheets) {
    const owner = name.formulaBindings.find(owner => owner.callerSheetId === sheet.id);
    if (!owner || owner.bindings.length !== 1) return false;
    const binding = owner.bindings[0], basis = binding.basis;
    const referenceSheetId = name.scope?.kind === "worksheet" ? name.scope.sheetId : sheet.id;
    if (binding.range.start.row !== 0 || binding.range.start.col !== 0
      || binding.range.end.row !== sheet.rows - 1 || binding.range.end.col !== sheet.columns - 1
      || anchor.row >= sheet.rows || anchor.col >= sheet.columns
      || basis.host.id !== sheet.id || (basis.referenceHost ?? basis.host).id !== referenceSheetId
      || basis.anchor.row !== anchor.row || basis.anchor.col !== anchor.col
      || binding.transforms.some(step => step.kind !== "convertTableToRange")) return false;
    const currentProgram = JSON.stringify(binding.transforms);
    if (basisFormula !== undefined && (basisFormula !== basis.formula || program !== currentProgram)) return false;
    basisFormula = basis.formula; program = currentProgram;
    if (getStructuredReferenceOccurrences(basis.formula).some(occurrence => occurrence.mode === "implicit" || occurrence.reference.area === "thisRow")) return false;
    const resolved = snapshot.definedNameFormula(key, sheet.id, anchor);
    if (!resolved || resolved.referenceSheetId !== referenceSheetId || result !== undefined && result !== resolved.input) return false;
    result = resolved.input;
  }
  // Keep the displayed template for callers on worksheets created after reopen.
  return result === name.refersTo;
}
