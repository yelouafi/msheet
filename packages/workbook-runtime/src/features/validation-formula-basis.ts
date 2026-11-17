import type {CellCoord, DataValidationCondition} from "@msheet/core/types";
import {isValidNamedRangeName} from "@msheet/core/named-ranges";
import {serializeDefinedName} from "@msheet/formula-language";
import type {Immutable} from "../internal/owned-data";

export type ValidationFormulaSlot = {readonly id: "formula" | "operand" | "operand2" | "namedRange" | "reference"; readonly formula: string};

/** Invalid name text must never become executable formula syntax after an edit. */
export function validationListFormula(condition: Immutable<DataValidationCondition>) {
  if (condition.kind === "list" && condition.source.kind === "reference") return condition.source.formula;
  if (condition.kind !== "list" || condition.source.kind !== "namedRange" || !isValidNamedRangeName(condition.source.name)) return undefined;
  return `=${serializeDefinedName(condition.source.name.trim())}`;
}

/** One description of validation formula ownership. Named lists carry synthetic
 * binding keys, but keep their source-name labels and have no condition anchor.
 * Numeric conditions may carry an anchor even when both operands are literals. */
export function validationFormulaBasis(condition: Immutable<DataValidationCondition>) {
  const slots: ValidationFormulaSlot[] = [];
  let anchored: boolean, anchor: Immutable<CellCoord> | undefined, needsImplicitAnchor: boolean;
  switch (condition.kind) {
    case "number":
      if (condition.operand.kind === "formula") slots.push({id: "operand", formula: condition.operand.formula});
      if (condition.operand2?.kind === "formula") slots.push({id: "operand2", formula: condition.operand2.formula});
      anchored = true;
      anchor = condition.formulaAnchor;
      needsImplicitAnchor = !anchor && slots.length > 0;
      break;
    case "customFormula":
      slots.push({id: "formula", formula: condition.formula});
      anchored = true;
      anchor = condition.formulaAnchor;
      needsImplicitAnchor = false;
      break;
    case "list": {
      const formula = validationListFormula(condition);
      if (formula !== undefined) slots.push({id: condition.source.kind === "reference" ? "reference" : "namedRange", formula});
      anchored = condition.source.kind === "reference";
      anchor = anchored ? condition.formulaAnchor : undefined;
      needsImplicitAnchor = anchored && !anchor;
      break;
    }
    case "boolean":
      anchored = false;
      anchor = undefined;
      needsImplicitAnchor = false;
      break;
    default: {
      const unhandled: never = condition;
      throw new TypeError(`Unhandled validation condition: ${String(unhandled)}`);
    }
  }
  return {
    slots, anchor, anchored, needsImplicitAnchor,
    rebuild(rewrite: (slot: ValidationFormulaSlot) => string = slot => slot.formula, nextAnchor?: Immutable<CellCoord>): Immutable<DataValidationCondition> {
      let next = condition;
      for (const slot of slots) {
        switch (slot.id) {
          // Synthetic names are binding identities, not editable expression labels.
          case "namedRange": continue;
          case "reference": {
            if (next.kind !== "list" || next.source.kind !== "reference") throw new TypeError("Reference slot requires a reference list.");
            const formula = rewrite(slot);
            if (formula !== slot.formula) next = {...next, source: {...next.source, formula}};
            break;
          }
          case "formula": {
            if (next.kind !== "customFormula") throw new TypeError("Formula slot requires a custom validation condition.");
            const formula = rewrite(slot);
            if (formula !== slot.formula) next = {...next, formula};
            break;
          }
          case "operand":
          case "operand2": {
            if (next.kind !== "number") throw new TypeError("Operand slot requires a numeric validation condition.");
            const formula = rewrite(slot);
            if (formula !== slot.formula) next = {...next, [slot.id]: {...next[slot.id], formula}};
            break;
          }
          default: {
            const unhandled: never = slot.id;
            throw new TypeError(`Unhandled validation formula slot: ${String(unhandled)}`);
          }
        }
      }
      if (nextAnchor !== undefined) {
        switch (next.kind) {
          case "number":
          case "customFormula": next = {...next, formulaAnchor: nextAnchor}; break;
          case "list": if (next.source.kind === "reference") next = {...next, formulaAnchor: nextAnchor}; break;
          case "boolean": break;
          default: {
            const unhandled: never = next;
            throw new TypeError(`Unhandled validation condition anchor: ${String(unhandled)}`);
          }
        }
      }
      return next;
    },
  };
}
