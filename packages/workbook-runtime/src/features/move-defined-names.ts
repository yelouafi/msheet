import {getNamedRangeScope} from "@msheet/core/named-ranges";
import type {CellCoord} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {AuthoredName} from "../model/workbook";
import type {MoveFormulaNameScope} from "../model/move-formula-name-scope";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {moveNameTargets} from "./move-name-targets";
import {moveNameFormulaBindings} from "./move-name-formula-bindings";
import {moveCellContent} from "./move-cell-content";

/** Settle direct targets, current formula definitions and historical callers
 * together. Formula-name authoring coordinates and lookup scopes do not move.
 * Caller grids must already include any destination growth. Pivot result names
 * and broken owners stay with their dedicated lifecycle participants. */
export function moveDefinedNames(names: Readonly<Record<string, Immutable<AuthoredName>>>,
  callers: Parameters<typeof moveNameFormulaBindings>[1],
  move: {readonly bounds: Immutable<RectBounds>; readonly start: Readonly<CellCoord>; readonly nameScope: MoveFormulaNameScope; readonly formulaBounds?: Immutable<RectBounds>},
  budget: CalculationBudget, registry: FormulaFunctionRegistryReadView) {
  const scope = move.nameScope;
  const targets = moveNameTargets(names, {...move, sourceSheetId: scope.sourceSheetId,
    targetSheetId: scope.targetSheetId, targetSheetName: scope.targetSheetName}, budget);
  const hosts = new Map(callers.map(caller => {
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    return [caller.id, caller] as const;
  }));
  let result: Record<string, Immutable<AuthoredName>> | undefined;
  for (const key in names) {
    if (!Object.hasOwn(names, key)) continue;
    budget.charge("maxCellReads", 1);
    const name = names[key];
    if (name.refersTo === undefined || name.referenceError || name.source) continue;
    const nameScope = getNamedRangeScope(name), host = hosts.get(nameScope.kind === "worksheet" ? nameScope.sheetId : name.sheetId);
    if (!host) throw new TypeError("Missing formula-name definition reference host.");
    const rewritten = moveCellContent({kind: "formula", formula: name.refersTo}, {
      sourceSheetName: scope.sourceSheetName, targetSheetName: scope.targetSheetName,
      sourceStart: (move.formulaBounds ?? move.bounds).topLeft, sourceEnd: (move.formulaBounds ?? move.bounds).bottomRight, targetStart: move.start,
      referenceHostSheetName: host.name, outputHostSheetName: host.name,
    }, budget);
    if (rewritten.kind !== "formula") throw new TypeError("Formula-name move lost its definition.");
    const formulaBindings = moveNameFormulaBindings(name, callers, move, budget, registry);
    if (!result) {
      result = Object.create(null) as Record<string, Immutable<AuthoredName>>;
      for (const targetKey in targets) if (Object.hasOwn(targets, targetKey)) {
        budget.charge("maxMaterializedCells", 1); result[targetKey] = targets[targetKey];
      }
    }
    budget.charge("maxMaterializedCells", 1);
    result[key] = ownData({...name, refersTo: rewritten.formula, formulaBindings});
  }
  return result ? ownData(result) : targets;
}
