import { getNamedRangeScope } from "@msheet/core/named-ranges";
import type { NamedRange } from "@msheet/core/types";
import type { NameFormulaBinding } from "../model/name-formula-binding";
import { ownData, type Immutable } from "../internal/owned-data";
import { readDocumentRecord } from "../model/document-record";
import type { CalculationBudget } from "../model/calculation-limits";
import { decodeDocumentFormulaBindings } from "./document-formula-binding";

/** Decode complete named-formula caller coverage. The document owner must add
 * programs for new sheets/boundaries before persisting. No unbound fallbacks may
 * silently discard structural history within an existing caller grid. */
export function decodeDocumentNameBindings(input: unknown, name: Immutable<NamedRange>,
  sheets: Readonly<Record<string, {readonly name: string; readonly gridRows: number; readonly gridCols: number}>>,
  budget: CalculationBudget) {
  if (name.refersTo === undefined || name.referenceError || name.source) throw new TypeError("Bindings require a formula-name owner.");
  if (!Array.isArray(input) || Object.getPrototypeOf(input) !== Array.prototype) throw new TypeError("Invalid named-formula binding list.");
  const ids = Object.keys(sheets), seen = new Set<string>(), scope = getNamedRangeScope(name);
  budget.charge("maxMaterializedCells", input.length + ids.length);
  if (input.length !== ids.length) throw new TypeError("Incomplete named-formula caller ownership.");
  const result: Immutable<NameFormulaBinding>[] = [];
  for (let i = 0; i < input.length; i++) {
    const entry = Object.getOwnPropertyDescriptor(input, String(i));
    if (!entry || !("value" in entry)) throw new TypeError("Invalid named-formula binding entry.");
    const owner = readDocumentRecord(entry.value, ["callerSheetId", "bindings"]);
    if (typeof owner.callerSheetId !== "string" || !Object.hasOwn(sheets, owner.callerSheetId) || seen.has(owner.callerSheetId))
      throw new TypeError("Invalid named-formula caller owner.");
    const id = owner.callerSheetId, sheet = sheets[id]; seen.add(id);
    const referenceId = scope.kind === "worksheet" ? scope.sheetId : id;
    if (!Object.hasOwn(sheets, referenceId)) throw new TypeError("Missing named-formula reference sheet.");
    const bindings = decodeDocumentFormulaBindings(owner.bindings, id,
      [{start: {row: 0, col: 0}, end: {row: sheet.gridRows - 1, col: sheet.gridCols - 1}}],
      {rows: sheet.gridRows, cols: sheet.gridCols}, budget);
    for (const binding of bindings) {
      budget.charge("maxCellReads", 1);
      let originalHost = binding.basis.host;
      for (let index = binding.transforms.length - 1; index >= 0; index--) {
        budget.charge("maxDependencyEdges", 1);
        const step = binding.transforms[index];
        if (step.kind === "rehost") originalHost = step.source;
        else if (step.kind === "move" && step.relocate) originalHost = {id: step.nameScope.sourceSheetId, name: step.nameScope.sourceSheetName};
      }
      const reference = binding.basis.referenceHost ?? originalHost;
      // A historical basis may precede the current authored formula. Validate
      // its scope/geometry, not text equality with the new-caller definition.
      let hostName = binding.basis.host.name, referenceName = reference.name, replayReferenceId = reference.id;
      for (const step of binding.transforms) {
        budget.charge("maxDependencyEdges", 1);
        if (step.kind === "rehost") {replayReferenceId = step.target.id; referenceName = step.target.name;}
        if (step.kind === "move" && step.relocate && !step.preserveReferenceHost) {
          replayReferenceId = step.nameScope.targetSheetId; referenceName = step.nameScope.targetSheetName;
        }
        if (step.kind !== "renameSheet") continue;
        if (step.sheetId === id) hostName = step.newName;
        if (step.sheetId === replayReferenceId) referenceName = step.newName;
      }
      if (replayReferenceId !== referenceId)
        throw new TypeError("Named-formula binding basis disagrees with its owner.");
      if (hostName !== sheet.name || referenceName !== sheets[referenceId].name)
        throw new TypeError("Named-formula binding sheet history disagrees with current owners.");
    }
    result.push({callerSheetId: id, bindings});
  }
  return ownData(result);
}
