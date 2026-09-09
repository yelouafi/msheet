import { getNamedRangeScope } from "@msheet/core/named-ranges";
import { rewriteFormulaReferenceCoordinates } from "@msheet/formula-language";
import type { AuthoredName } from "../model/workbook";
import type { CellShift } from "../internal/cell-shift";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { rewriteCellShiftFormulaReferences, validateCellShiftFormulaReferences } from "./cell-shift-formula-references";
import { prepareCellShiftNameBindings } from "./cell-shift-name-bindings";
type Sheet = {readonly id: string; readonly name: string; readonly gridRows: number; readonly gridCols: number};

/** Rectangular targets use reference geometry. Formula names retain historical
 * callers when either coordinate can change reference or lane membership. */
export function prepareCellShiftNames(names: Readonly<Record<string, Immutable<AuthoredName>>>,
  sheets: Readonly<Record<string, Sheet>>, targetId: string, shift: CellShift, budget: CalculationBudget) {
  const target = sheets[targetId];
  if (!target) throw new TypeError("Missing cell shift name target worksheet.");
  const result: Record<string, Immutable<AuthoredName>> = Object.create(null);
  let changed = false;
  for (const [key, name] of Object.entries(names)) {
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    result[key] = name;
    if (name.referenceError || name.source) continue;
    let next: Immutable<AuthoredName>;
    if (name.refersTo === undefined) {
      if (name.sheetId !== targetId) continue;
      if (shift.affects(name)) {
        if (shift.kind === "delete" && shift.laneRelation(name) === "partial")
          throw new TypeError("Cell deletion would split a rectangular name target.");
        // Any overlap with the insertion overflow loses an authored target,
        // including a target that also has members outside the shifted lane.
        if (shift.kind === "insert" && Math.max(name.start[shift.axis], name.end[shift.axis]) >= Math.max(shift.index, shift.size - shift.count))
          throw new TypeError("Cell insertion would discard part of a named range.");
      }
      const range = shift.mapRange(name);
      next = range ? {...name, start: range.start, end: range.end} : {...name, referenceError: "#REF!"};
    } else {
      const scope = getNamedRangeScope(name), author = sheets[name.sheetId];
      const reference = scope.kind === "worksheet" ? sheets[scope.sheetId] : author;
      if (!author || !reference) throw new TypeError("Missing formula-name authoring or reference worksheet.");
      let callerDependent = false;
      budget.charge("maxExpressionSteps", name.refersTo.length);
      rewriteFormulaReferenceCoordinates(name.refersTo, {hostSheetName: scope.kind === "worksheet" ? reference.name : "", targetSheetName: null,
        mapRange(start, end, anchors) {
          budget.charge("maxDependencyEdges", 1);
          if (anchors.sheetName === "" || !anchors.start.absRow || !anchors.end.absRow || !anchors.start.absCol || !anchors.end.absCol) callerDependent = true;
          return {start, end};
        }});
      // A caller-independent name has one surviving formula owner even when no
      // cell currently uses it. Bound names instead retain per-caller history;
      // their display formula is not an authoritative reference instance.
      if (!name.formulaBindings && !callerDependent)
        validateCellShiftFormulaReferences(name.refersTo, reference.name, target.name, shift, budget);
      const refersTo = rewriteCellShiftFormulaReferences(name.refersTo, reference.name, target.name, shift, budget);
      const anchor = name.baseCell ?? name.start;
      const baseCell = name.sheetId === targetId ? shift.mapCoordinate(anchor) ?? {...anchor, [shift.axis]: Math.min(shift.index, shift.size - 1)} : anchor;
      next = {...name, refersTo, baseCell};
      if (name.formulaBindings || callerDependent) next = {...next, formulaBindings: prepareCellShiftNameBindings(name, next, sheets, target, shift, budget)};
    }
    if (!equalData(next, name)) {result[key] = ownData(next); changed = true;}
  }
  return changed ? ownData(result) : names;
}
