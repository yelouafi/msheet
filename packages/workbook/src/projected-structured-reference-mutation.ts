import { cellKey, parseKey } from "@msheet/core/cell-address";
import { ErrorType } from "@msheet/core/errors";
import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import {
  getSpreadsheetTableBounds,
  getSpreadsheetTableDataBodyBounds,
  getSpreadsheetTableTotalRowBounds,
} from "@msheet/core/tables";
import type {
  CellCoord,
  SelectionRange,
  SpreadsheetTable,
} from "@msheet/core/types";
import {
  getStructuredReferenceOccurrences,
  isFormulaInput,
  replaceStructuredReferenceOccurrences,
  type StructuredReferenceOccurrence,
} from "@msheet/formula-language";
import type { SpreadsheetDocumentState } from "./document-state";
import type { DeletedTableColumnInvalidation } from "./workbook-kernel-shared";
import {
  inspectStructuredReferenceResolution,
  resolveStructuredReferenceTable,
  structuredReferenceTargetsTableColumns,
  type StructuredReferenceContext,
} from "./formula/structured-references";
import {
  rewriteFormulaReferencesForStructuralEdit,
  transformRangeForStructuralEdit,
  type StructuralEdit,
} from "./structural";
import { rewriteConditionalFormatConditionFormulas } from "./conditional-format-formulas";
import {
  rewriteDataValidationConditionFormulas,
  transformDataValidationRanges,
} from "./data-validation";

export type ProjectedStructuredReferenceFormulaDisposition =
  | { kind: "unchanged"; formula: string }
  | { kind: "rewrite"; formula: string }
  | { kind: "conflict"; formulas: readonly string[] };

/** Ephemeral, command-local plan. It is never part of WorkbookDocument storage. */
export interface ProjectedStructuredReferenceMutationPlan {
  readonly projectedTables: Record<string, SpreadsheetTable>;
  readonly invalidations: readonly DeletedTableColumnInvalidation[];
  readonly dispositions: ReadonlyMap<
    FormulaOwnerKey,
    ProjectedStructuredReferenceFormulaDisposition
  >;
  readonly hasConflict: boolean;
}

type FormulaOwnerIdentity =
  | readonly ["cell", sheetStorageKey: string, coordKey: string]
  | readonly ["name", storageKey: string]
  | readonly [
      "table",
      tableStorageKey: string,
      projectedColumnOrdinal: number,
      slot: "calculated" | "total",
    ]
  | readonly [
      "rule",
      kind: "cf" | "dv",
      sheetStorageKey: string,
      projectedRuleOrdinal: number,
      slot: number,
    ];

type FormulaOwnerKey = string & { readonly __formulaOwnerKey: unique symbol };

function formulaOwnerKey(identity: FormulaOwnerIdentity): FormulaOwnerKey {
  // JSON's quoted tuple encoding is injective for arbitrary storage keys and
  // the plan-local non-negative ordinals used by projected owners/formula slots.
  return JSON.stringify(identity) as FormulaOwnerKey;
}

interface PlanInput {
  document: SpreadsheetDocumentState;
  edit: StructuralEdit;
  projectedTables: Record<string, SpreadsheetTable>;
  invalidations: readonly DeletedTableColumnInvalidation[];
  locale?: string;
  decimalSeparator: string;
}

interface FormulaProjectionOptions {
  contexts: readonly StructuredReferenceContext[] | "dynamic";
  currentTables: Record<string, SpreadsheetTable>;
  edit: StructuralEdit;
  hostSheetName: string;
  invalidations: readonly DeletedTableColumnInvalidation[];
  locale?: string;
  decimalSeparator: string;
  projectedTables: Record<string, SpreadsheetTable>;
}

function intersection(left: RectBounds, right: RectBounds): RectBounds | null {
  const top = Math.max(left.topLeft.row, right.topLeft.row);
  const bottom = Math.min(left.bottomRight.row, right.bottomRight.row);
  const start = Math.max(left.topLeft.col, right.topLeft.col);
  const end = Math.min(left.bottomRight.col, right.bottomRight.col);
  return top <= bottom && start <= end
    ? {
        topLeft: { row: top, col: start },
        bottomRight: { row: bottom, col: end },
      }
    : null;
}

function containsCoord(bounds: RectBounds, coord: CellCoord): boolean {
  return coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col;
}

function findOutsideTableCoord(
  bounds: RectBounds,
  tables: readonly SpreadsheetTable[],
): CellCoord | null {
  const rows = new Set([bounds.topLeft.row, bounds.bottomRight.row]);
  const columns = new Set([bounds.topLeft.col, bounds.bottomRight.col]);
  for (const table of tables) {
    const overlap = intersection(bounds, getSpreadsheetTableBounds(table));
    if (!overlap) continue;
    rows.add(overlap.topLeft.row);
    rows.add(Math.min(bounds.bottomRight.row, overlap.bottomRight.row + 1));
    columns.add(overlap.topLeft.col);
    columns.add(Math.min(bounds.bottomRight.col, overlap.bottomRight.col + 1));
  }
  for (const row of rows) {
    for (const col of columns) {
      const coord = { row, col };
      if (
        containsCoord(bounds, coord)
        && !tables.some((table) => containsCoord(getSpreadsheetTableBounds(table), coord))
      ) {
        return coord;
      }
    }
  }
  return null;
}

function getProjectedRuleContexts(
  sheetId: string,
  ranges: readonly SelectionRange[],
  projectedTables: Record<string, SpreadsheetTable>,
): StructuredReferenceContext[] {
  const contexts: StructuredReferenceContext[] = [];
  const seen = new Set<string>();
  const sheetTables = Object.values(projectedTables).filter((table) => table.sheetId === sheetId);
  const push = (currentCell: CellCoord): void => {
    const key = `${currentCell.row},${currentCell.col}`;
    if (seen.has(key)) return;
    seen.add(key);
    contexts.push({ tables: projectedTables, currentSheetId: sheetId, currentCell });
  };

  for (const range of ranges) {
    const rangeBounds = normalizeBounds(range);
    for (const table of sheetTables) {
      const tableOverlap = intersection(rangeBounds, getSpreadsheetTableBounds(table));
      if (!tableOverlap) continue;

      const bodyBounds = getSpreadsheetTableDataBodyBounds(table);
      const bodyOverlap = bodyBounds ? intersection(tableOverlap, bodyBounds) : null;
      if (bodyOverlap) push(bodyOverlap.topLeft);

      const totalBounds = getSpreadsheetTableTotalRowBounds(table);
      const totalOverlap = totalBounds ? intersection(tableOverlap, totalBounds) : null;
      if (totalOverlap) push(totalOverlap.topLeft);

      const nonBodyCandidate = [
        tableOverlap.topLeft,
        tableOverlap.bottomRight,
      ].find((coord) => !bodyBounds || !containsCoord(bodyBounds, coord));
      if (nonBodyCandidate) push(nonBodyCandidate);
    }

    const outsideCoord = findOutsideTableCoord(rangeBounds, sheetTables);
    if (outsideCoord) push(outsideCoord);
  }
  return contexts;
}

function getProjectedRanges(
  sheetId: string,
  ranges: readonly SelectionRange[],
  edit: StructuralEdit,
): SelectionRange[] {
  return ranges.flatMap((range) => {
    if (sheetId !== edit.targetSheetId) {
      return [{ start: { ...range.start }, end: { ...range.end } }];
    }
    const projected = transformRangeForStructuralEdit(range, edit);
    return projected ? [projected] : [];
  });
}

function occurrenceTargetsInvalidation(
  occurrence: StructuredReferenceOccurrence,
  invalidation: DeletedTableColumnInvalidation,
  currentTable: SpreadsheetTable | undefined,
  currentTableStorageKey: string | undefined,
): boolean {
  if (
    !currentTable
    || (
      invalidation.tableStorageKey !== undefined
        ? currentTableStorageKey !== invalidation.tableStorageKey
        : currentTable.id !== invalidation.tableId
    )
  ) return false;
  return invalidation.tableDeleted === true
    || structuredReferenceTargetsTableColumns(
      occurrence.reference,
      currentTable,
      invalidation.columnNames,
    );
}

function findTableStorageKey(
  tables: Record<string, SpreadsheetTable>,
  table: SpreadsheetTable | undefined,
): string | undefined {
  if (!table) return undefined;
  return Object.entries(tables).find(([, candidate]) => candidate === table)?.[0];
}

function isAffectedOccurrence(
  occurrence: StructuredReferenceOccurrence,
  contexts: readonly StructuredReferenceContext[] | "dynamic",
  currentTables: Record<string, SpreadsheetTable>,
  projectedTables: Record<string, SpreadsheetTable>,
  invalidations: readonly DeletedTableColumnInvalidation[],
): boolean {
  if (occurrence.mode === "explicit") {
    const currentTable = resolveStructuredReferenceTable(occurrence.reference, {
      tables: currentTables,
      currentSheetId: "",
    });
    const currentTableStorageKey = findTableStorageKey(currentTables, currentTable);
    return invalidations.some((invalidation) => (
      occurrenceTargetsInvalidation(
        occurrence,
        invalidation,
        currentTable,
        currentTableStorageKey,
      )
    ));
  }
  if (contexts === "dynamic") return false;

  return contexts.some((context) => {
    const projectedTable = resolveStructuredReferenceTable(occurrence.reference, {
      ...context,
      tables: projectedTables,
    });
    const tableStorageKey = findTableStorageKey(projectedTables, projectedTable);
    const currentTable = tableStorageKey === undefined
      ? undefined
      : currentTables[tableStorageKey];
    return invalidations.some((invalidation) => (
      occurrenceTargetsInvalidation(
        occurrence,
        invalidation,
        currentTable,
        tableStorageKey,
      )
    ));
  });
}

function projectFormula(
  formula: string,
  options: FormulaProjectionOptions,
): ProjectedStructuredReferenceFormulaDisposition {
  const projectedFormula = rewriteFormulaReferencesForStructuralEdit(
    formula,
    options.edit,
    options.hostSheetName,
    { locale: options.locale, decimalSeparator: options.decimalSeparator },
  );
  const occurrences = getStructuredReferenceOccurrences(projectedFormula);
  const affected = new Set(occurrences.filter((occurrence) => (
    isAffectedOccurrence(
      occurrence,
      options.contexts,
      options.currentTables,
      options.projectedTables,
      options.invalidations,
    )
  )));
  if (affected.size === 0) {
    return { kind: "unchanged", formula: projectedFormula };
  }

  const contexts = options.contexts === "dynamic"
    ? [{ tables: options.projectedTables, currentSheetId: "" }]
    : options.contexts;
  const outputs = new Set<string>();
  for (const context of contexts) {
    outputs.add(replaceStructuredReferenceOccurrences(
      projectedFormula,
      occurrences,
      (occurrence) => {
        if (!affected.has(occurrence)) return undefined;
        if (options.contexts === "dynamic" && occurrence.mode === "implicit") {
          return undefined;
        }
        const resolution = inspectStructuredReferenceResolution(occurrence.reference, {
          ...context,
          tables: options.projectedTables,
        });
        return resolution.resolves ? undefined : ErrorType.REF;
      },
    ));
  }

  if (outputs.size > 1) {
    return { kind: "conflict", formulas: [...outputs] };
  }
  const output = outputs.values().next().value as string | undefined;
  if (output === undefined || output === projectedFormula) {
    return { kind: "unchanged", formula: projectedFormula };
  }
  return { kind: "rewrite", formula: output };
}

function cellOwnerKey(sheetStorageKey: string, coord: CellCoord): FormulaOwnerKey {
  return formulaOwnerKey(["cell", sheetStorageKey, cellKey(coord.row, coord.col)]);
}

function namedOwnerKey(storageKey: string): FormulaOwnerKey {
  return formulaOwnerKey(["name", storageKey]);
}

function tableOwnerKey(
  tableStorageKey: string,
  projectedColumnOrdinal: number,
  slot: "calculated" | "total",
): FormulaOwnerKey {
  return formulaOwnerKey(["table", tableStorageKey, projectedColumnOrdinal, slot]);
}

function ruleOwnerKey(
  kind: "cf" | "dv",
  sheetStorageKey: string,
  projectedRuleOrdinal: number,
  slot: number,
): FormulaOwnerKey {
  return formulaOwnerKey([
    "rule",
    kind,
    sheetStorageKey,
    projectedRuleOrdinal,
    slot,
  ]);
}

function fixedTableContext(
  table: SpreadsheetTable,
  columnOrdinal: number,
  slot: "calculated" | "total",
  projectedTables: Record<string, SpreadsheetTable>,
): StructuredReferenceContext {
  const bounds = getSpreadsheetTableBounds(table);
  const col = bounds.topLeft.col + columnOrdinal;
  const body = getSpreadsheetTableDataBodyBounds(table);
  const totals = getSpreadsheetTableTotalRowBounds(table);
  const row = slot === "total"
    ? totals?.topLeft.row ?? bounds.bottomRight.row
    : body?.topLeft.row ?? bounds.topLeft.row;
  return {
    tables: projectedTables,
    currentSheetId: table.sheetId,
    currentCell: { row, col },
  };
}

function getProjectedTableColumnOrdinal(
  table: SpreadsheetTable,
  projectedTable: SpreadsheetTable,
  sourceColumnOrdinal: number,
  edit: StructuralEdit,
): number | null {
  if (table.sheetId !== edit.targetSheetId || edit.axis !== "column") {
    return sourceColumnOrdinal < projectedTable.columns.length
      ? sourceColumnOrdinal
      : null;
  }

  const bounds = getSpreadsheetTableBounds(table);
  const currentCoord = {
    row: bounds.topLeft.row,
    col: bounds.topLeft.col + sourceColumnOrdinal,
  };
  const projected = transformRangeForStructuralEdit(
    { start: currentCoord, end: currentCoord },
    edit,
  );
  if (!projected) return null;
  const projectedBounds = getSpreadsheetTableBounds(projectedTable);
  const ordinal = projected.start.col - projectedBounds.topLeft.col;
  return ordinal >= 0 && ordinal < projectedTable.columns.length ? ordinal : null;
}

export function createProjectedStructuredReferenceMutationPlan(
  input: PlanInput,
): ProjectedStructuredReferenceMutationPlan {
  const dispositions = new Map<
    FormulaOwnerKey,
    ProjectedStructuredReferenceFormulaDisposition
  >();
  const project = (
    key: FormulaOwnerKey,
    formula: string,
    hostSheetName: string,
    contexts: readonly StructuredReferenceContext[] | "dynamic",
  ): void => {
    dispositions.set(key, projectFormula(formula, {
      contexts,
      currentTables: input.document.tables,
      edit: input.edit,
      hostSheetName,
      invalidations: input.invalidations,
      locale: input.locale,
      decimalSeparator: input.decimalSeparator,
      projectedTables: input.projectedTables,
    }));
  };

  for (const [storageKey, namedRange] of Object.entries(input.document.namedRanges)) {
    if (!namedRange.refersTo) continue;
    const hostSheetName = input.document.sheets[namedRange.sheetId]?.name
      ?? input.edit.targetSheetName;
    project(namedOwnerKey(storageKey), namedRange.refersTo, hostSheetName, "dynamic");
  }

  for (const [tableStorageKey, table] of Object.entries(input.document.tables)) {
    const projectedTable = input.projectedTables[tableStorageKey];
    if (!projectedTable) continue;
    const hostSheetName = input.document.sheets[table.sheetId]?.name;
    if (!hostSheetName) continue;
    for (let columnOrdinal = 0; columnOrdinal < table.columns.length; columnOrdinal += 1) {
      const column = table.columns[columnOrdinal]!;
      const projectedColumnOrdinal = getProjectedTableColumnOrdinal(
        table,
        projectedTable,
        columnOrdinal,
        input.edit,
      );
      if (projectedColumnOrdinal === null) continue;
      if (column.calculatedFormula) {
        project(
          tableOwnerKey(tableStorageKey, projectedColumnOrdinal, "calculated"),
          column.calculatedFormula,
          hostSheetName,
          [fixedTableContext(
            projectedTable,
            projectedColumnOrdinal,
            "calculated",
            input.projectedTables,
          )],
        );
      }
      if (column.total?.customFormula) {
        project(
          tableOwnerKey(tableStorageKey, projectedColumnOrdinal, "total"),
          column.total.customFormula,
          hostSheetName,
          [fixedTableContext(
            projectedTable,
            projectedColumnOrdinal,
            "total",
            input.projectedTables,
          )],
        );
      }
    }
  }

  for (const [sheetStorageKey, sheet] of Object.entries(input.document.sheets)) {
    for (const [coordKey, cell] of Object.entries(sheet.cells)) {
      if (!isFormulaInput(cell.input)) continue;
      const coord = parseKey(coordKey);
      const projectedRange = sheetStorageKey === input.edit.targetSheetId
        ? transformRangeForStructuralEdit({ start: coord, end: coord }, input.edit)
        : { start: coord, end: coord };
      if (!projectedRange) continue;
      const projectedCoord = projectedRange.start;
      project(
        cellOwnerKey(sheetStorageKey, projectedCoord),
        cell.input,
        sheet.name,
        [{
          tables: input.projectedTables,
          currentSheetId: sheetStorageKey,
          currentCell: projectedCoord,
        }],
      );
    }

    let projectedConditionalFormatOrdinal = 0;
    for (const rule of sheet.conditionalFormats ?? []) {
      const projectedRanges = getProjectedRanges(
        sheetStorageKey,
        rule.ranges,
        input.edit,
      );
      if (projectedRanges.length === 0) continue;
      const ruleOrdinal = projectedConditionalFormatOrdinal;
      projectedConditionalFormatOrdinal += 1;
      const contexts = getProjectedRuleContexts(
        sheetStorageKey,
        projectedRanges,
        input.projectedTables,
      );
      let slot = 0;
      rewriteConditionalFormatConditionFormulas(rule.condition, (formula) => {
        project(
          ruleOwnerKey("cf", sheetStorageKey, ruleOrdinal, slot),
          formula,
          sheet.name,
          contexts,
        );
        slot += 1;
        return formula;
      });
    }

    let projectedDataValidationOrdinal = 0;
    for (const rule of sheet.dataValidationRules ?? []) {
      const projectedRule = transformDataValidationRanges([rule], (bounds) => {
        if (sheetStorageKey !== input.edit.targetSheetId) return bounds;
        const projectedRange = transformRangeForStructuralEdit({
          start: bounds.topLeft,
          end: bounds.bottomRight,
        }, input.edit);
        return projectedRange ? normalizeBounds(projectedRange) : null;
      })?.[0];
      if (!projectedRule) continue;
      const ruleOrdinal = projectedDataValidationOrdinal;
      projectedDataValidationOrdinal += 1;
      const contexts = getProjectedRuleContexts(
        sheetStorageKey,
        projectedRule.ranges,
        input.projectedTables,
      );
      let slot = 0;
      rewriteDataValidationConditionFormulas(projectedRule.condition, (formula) => {
        project(
          ruleOwnerKey("dv", sheetStorageKey, ruleOrdinal, slot),
          formula,
          sheet.name,
          contexts,
        );
        slot += 1;
        return formula;
      });
    }
  }

  return {
    projectedTables: input.projectedTables,
    invalidations: input.invalidations,
    dispositions,
    hasConflict: [...dispositions.values()].some((disposition) => (
      disposition.kind === "conflict"
    )),
  };
}

function rewrittenFormula(
  plan: ProjectedStructuredReferenceMutationPlan,
  key: FormulaOwnerKey,
): string | undefined {
  const disposition = plan.dispositions.get(key);
  return disposition?.kind === "rewrite" ? disposition.formula : undefined;
}

export function applyProjectedStructuredReferenceMutationPlan(
  document: SpreadsheetDocumentState,
  plan: ProjectedStructuredReferenceMutationPlan,
): Array<{ sheetId: string; coord: CellCoord }> {
  const changedCells: Array<{ sheetId: string; coord: CellCoord }> = [];

  for (const [storageKey, namedRange] of Object.entries(document.namedRanges)) {
    const formula = rewrittenFormula(plan, namedOwnerKey(storageKey));
    if (formula !== undefined) namedRange.refersTo = formula;
  }

  for (const [tableStorageKey, table] of Object.entries(document.tables)) {
    for (let columnOrdinal = 0; columnOrdinal < table.columns.length; columnOrdinal += 1) {
      const column = table.columns[columnOrdinal]!;
      const calculatedFormula = rewrittenFormula(
        plan,
        tableOwnerKey(tableStorageKey, columnOrdinal, "calculated"),
      );
      if (calculatedFormula !== undefined) column.calculatedFormula = calculatedFormula;
      const totalFormula = rewrittenFormula(
        plan,
        tableOwnerKey(tableStorageKey, columnOrdinal, "total"),
      );
      if (totalFormula !== undefined && column.total) {
        column.total = { ...column.total, customFormula: totalFormula };
      }
    }
  }

  for (const [sheetStorageKey, sheet] of Object.entries(document.sheets)) {
    for (const [coordKey, cell] of Object.entries(sheet.cells)) {
      const coord = parseKey(coordKey);
      const formula = rewrittenFormula(plan, cellOwnerKey(sheetStorageKey, coord));
      if (formula === undefined || formula === cell.input) continue;
      cell.input = formula;
      changedCells.push({ sheetId: sheetStorageKey, coord });
    }

    if (sheet.conditionalFormats) {
      sheet.conditionalFormats = sheet.conditionalFormats.map((rule, ruleOrdinal) => {
        let slot = 0;
        const condition = rewriteConditionalFormatConditionFormulas(
          rule.condition,
          (formula) => {
            const rewritten = rewrittenFormula(
              plan,
              ruleOwnerKey("cf", sheetStorageKey, ruleOrdinal, slot),
            );
            slot += 1;
            return rewritten ?? formula;
          },
        );
        return condition === rule.condition ? rule : { ...rule, condition };
      });
    }

    if (sheet.dataValidationRules) {
      sheet.dataValidationRules = sheet.dataValidationRules.map((rule, ruleOrdinal) => {
        let slot = 0;
        const condition = rewriteDataValidationConditionFormulas(
          rule.condition,
          (formula) => {
            const rewritten = rewrittenFormula(
              plan,
              ruleOwnerKey("dv", sheetStorageKey, ruleOrdinal, slot),
            );
            slot += 1;
            return rewritten ?? formula;
          },
        );
        return condition === rule.condition ? rule : { ...rule, condition };
      });
    }
  }

  return changedCells;
}
