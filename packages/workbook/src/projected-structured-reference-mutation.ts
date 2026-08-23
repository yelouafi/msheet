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
  ConditionalFormatRule,
  DataValidationRule,
  SelectionRange,
  SheetObject,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/core/types";
import {
  cloneConditionalFormatRule,
  normalizeConditionalFormatRules,
} from "@msheet/conditional-formatting";
import {
  getStructuredReferenceOccurrences,
  isFormulaInput,
  replaceStructuredReferenceOccurrences,
  type FormulaFunctionRegistry,
  type StructuredReferenceOccurrence,
} from "@msheet/formula-language";
import type { SpreadsheetDocumentState } from "./document-state";
import type {
  DeletedTableColumnInvalidation,
  WorkbookRuntimeIdentity,
} from "./workbook-kernel-shared";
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
  cloneDataValidationRule,
  rewriteDataValidationConditionFormulas,
  transformDataValidationRanges,
} from "./data-validation";
import type {
  PivotTableId,
  PivotTableResultState,
  SpreadsheetPivotTable,
} from "./pivot";

export type ProjectedStructuredReferenceFormulaDisposition =
  | { kind: "unchanged"; formula: string }
  | { kind: "rewrite"; formula: string }
  | { kind: "conflict"; formulas: readonly string[] };

/** Ephemeral, command-local plan. It is never part of WorkbookDocument storage. */
export interface ProjectedStructuredReferenceMutationPlan {
  /** Exact runtime/revision from which `beforeDocument` was cloned. */
  readonly sourceRuntimeIdentity: WorkbookRuntimeIdentity;
  readonly sourceRuntimeRevision: number;
  /** Frozen canonical edit used by every projected participant. */
  readonly edit: Readonly<StructuralEdit>;
  /** Immutable command-local input. Every delete participant plans from this snapshot. */
  readonly beforeDocument: SpreadsheetDocumentState;
  readonly projectedTables: Record<string, SpreadsheetTable>;
  readonly invalidations: readonly DeletedTableColumnInvalidation[];
  readonly projectedTableColumnOrdinals: ReadonlyMap<string, readonly (number | null)[]>;
  readonly patches: readonly ProjectedStructuredReferencePatch[];
  readonly hasConflict: boolean;
  /** Deterministic diagnostics used to keep warm planning sparse. */
  readonly work: {
    readonly indexedFormulaOwnersVisited: number;
    readonly changedFormulaOwners: number;
    readonly ownerIndexCacheHit: boolean;
  };
}

/** Canonical delete-only transaction plan shared by preflight and commit. */
export interface CellShiftDeleteMutationPlan
  extends ProjectedStructuredReferenceMutationPlan {
  readonly structuralProjection: {
    readonly sheets: Record<string, Worksheet>;
    readonly namedRanges: SpreadsheetDocumentState["namedRanges"];
    readonly sheetObjects: Record<string, SheetObject>;
  };
  readonly projectedPivotSources: SpreadsheetDocumentState["pivotSources"];
  readonly projectedPivotTables: Record<PivotTableId, SpreadsheetPivotTable>;
  readonly projectedPivotResultStates: ReadonlyMap<PivotTableId, PivotTableResultState>;
  readonly pivotPreflightAllowed: boolean;
}

export type StructuredReferenceFormulaOwner =
  | {
      readonly kind: "cell";
      readonly sheetStorageKey: string;
      readonly sourceCoordKey: string;
      readonly formula: string;
    }
  | {
      readonly kind: "name";
      readonly storageKey: string;
      readonly formula: string;
    }
  | {
      readonly kind: "table";
      readonly tableStorageKey: string;
      readonly sourceColumnOrdinal: number;
      readonly slot: "calculated" | "total";
      readonly formula: string;
    }
  | {
      readonly kind: "conditionalFormat" | "dataValidation";
      readonly sheetStorageKey: string;
      /** Canonical normalized ordinal for CF; durable storage ordinal for DV. */
      readonly sourceRuleOrdinal: number;
      readonly slot: number;
      readonly formula: string;
    };

export interface StructuredReferenceOwnerIndex {
  readonly owners: readonly StructuredReferenceFormulaOwner[];
}

const planSourceDocuments = new WeakMap<object, SpreadsheetDocumentState>();

export function bindProjectedMutationPlanSourceDocument<
  Plan extends ProjectedStructuredReferenceMutationPlan,
>(plan: Plan, document: SpreadsheetDocumentState): Plan {
  planSourceDocuments.set(plan, document);
  return plan;
}

export function getProjectedMutationPlanSourceDocument(
  plan: ProjectedStructuredReferenceMutationPlan,
): SpreadsheetDocumentState | undefined {
  return planSourceDocuments.get(plan);
}

export type ProjectedStructuredReferencePatch =
  | {
      readonly kind: "cell";
      readonly sheetStorageKey: string;
      readonly projectedCoordKey: string;
      readonly formula: string;
    }
  | {
      readonly kind: "name";
      readonly storageKey: string;
      readonly formula: string;
    }
  | {
      readonly kind: "table";
      readonly tableStorageKey: string;
      readonly projectedColumnOrdinal: number;
      readonly slot: "calculated" | "total";
      readonly formula: string;
    }
  | {
      readonly kind: "conditionalFormat";
      readonly sheetStorageKey: string;
      readonly projectedRuleOrdinal: number;
      readonly condition: ConditionalFormatRule["condition"];
    }
  | {
      readonly kind: "dataValidation";
      readonly sheetStorageKey: string;
      readonly projectedRuleOrdinal: number;
      readonly condition: DataValidationRule["condition"];
    };

interface PlanInput {
  document: SpreadsheetDocumentState;
  sourceRuntimeIdentity: WorkbookRuntimeIdentity;
  sourceRuntimeRevision: number;
  sourceDocumentIdentity: SpreadsheetDocumentState;
  edit: StructuralEdit;
  projectedTables: Record<string, SpreadsheetTable>;
  projectedSheets: Record<string, Worksheet>;
  invalidations: readonly DeletedTableColumnInvalidation[];
  ownerIndex: StructuredReferenceOwnerIndex;
  ownerIndexCacheHit: boolean;
  locale?: string;
  decimalSeparator: string;
  functionRegistry?: FormulaFunctionRegistry;
}

interface FormulaProjectionOptions {
  alreadyProjectedFormula?: string;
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
  const projectedFormula = options.alreadyProjectedFormula
    ?? rewriteFormulaReferencesForStructuralEdit(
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

type StructuredReferenceOwnerKind = StructuredReferenceFormulaOwner["kind"];
interface StructuredReferenceOwnerIndexOptions {
  functionRegistry?: FormulaFunctionRegistry;
}
type StructuredReferenceOwnerVisitor = (
  document: SpreadsheetDocumentState,
  push: (owner: StructuredReferenceFormulaOwner) => void,
  options: StructuredReferenceOwnerIndexOptions,
) => void;

function pushStructuredReferenceOwner(
  owner: StructuredReferenceFormulaOwner,
  push: (owner: StructuredReferenceFormulaOwner) => void,
): void {
  if (getStructuredReferenceOccurrences(owner.formula).length > 0) push(owner);
}

/**
 * Runtime-consumed and compile-time-exhaustive registry of durable structured
 * reference formula owner families. The index is deliberately rebuildable;
 * no owner object references escape into a later document revision.
 */
const STRUCTURED_REFERENCE_OWNER_VISITORS = {
  cell: (document, push) => {
    for (const [sheetStorageKey, sheet] of Object.entries(document.sheets)) {
      for (const [sourceCoordKey, cell] of Object.entries(sheet.cells)) {
        if (!isFormulaInput(cell.input)) continue;
        pushStructuredReferenceOwner({
          kind: "cell",
          sheetStorageKey,
          sourceCoordKey,
          formula: cell.input,
        }, push);
      }
    }
  },
  name: (document, push) => {
    for (const [storageKey, namedRange] of Object.entries(document.namedRanges)) {
      if (!namedRange.refersTo) continue;
      pushStructuredReferenceOwner({
        kind: "name",
        storageKey,
        formula: namedRange.refersTo,
      }, push);
    }
  },
  table: (document, push) => {
    for (const [tableStorageKey, table] of Object.entries(document.tables)) {
      table.columns.forEach((column, sourceColumnOrdinal) => {
        if (column.calculatedFormula) {
          pushStructuredReferenceOwner({
            kind: "table",
            tableStorageKey,
            sourceColumnOrdinal,
            slot: "calculated",
            formula: column.calculatedFormula,
          }, push);
        }
        if (column.total?.customFormula) {
          pushStructuredReferenceOwner({
            kind: "table",
            tableStorageKey,
            sourceColumnOrdinal,
            slot: "total",
            formula: column.total.customFormula,
          }, push);
        }
      });
    }
  },
  conditionalFormat: (document, push, options) => {
    for (const [sheetStorageKey, sheet] of Object.entries(document.sheets)) {
      normalizeConditionalFormatRules(sheet.conditionalFormats, {
        functionRegistry: options.functionRegistry,
      }).forEach((rule, sourceRuleOrdinal) => {
        let slot = 0;
        rewriteConditionalFormatConditionFormulas(rule.condition, (formula) => {
          pushStructuredReferenceOwner({
            kind: "conditionalFormat",
            sheetStorageKey,
            sourceRuleOrdinal,
            slot,
            formula,
          }, push);
          slot += 1;
          return formula;
        });
      });
    }
  },
  dataValidation: (document, push) => {
    for (const [sheetStorageKey, sheet] of Object.entries(document.sheets)) {
      (sheet.dataValidationRules ?? []).forEach((rule, sourceRuleOrdinal) => {
        let slot = 0;
        rewriteDataValidationConditionFormulas(rule.condition, (formula) => {
          pushStructuredReferenceOwner({
            kind: "dataValidation",
            sheetStorageKey,
            sourceRuleOrdinal,
            slot,
            formula,
          }, push);
          slot += 1;
          return formula;
        });
      });
    }
  },
} satisfies Record<StructuredReferenceOwnerKind, StructuredReferenceOwnerVisitor>;

export function buildStructuredReferenceOwnerIndex(
  document: SpreadsheetDocumentState,
  options: StructuredReferenceOwnerIndexOptions = {},
): StructuredReferenceOwnerIndex {
  const owners: StructuredReferenceFormulaOwner[] = [];
  const push = (owner: StructuredReferenceFormulaOwner): void => {
    owners.push(owner);
  };
  for (const visitor of Object.values(STRUCTURED_REFERENCE_OWNER_VISITORS)) {
    visitor(document, push, options);
  }
  return { owners };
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
  const patches: ProjectedStructuredReferencePatch[] = [];
  const projectedTableColumnOrdinals = new Map<string, readonly (number | null)[]>();
  for (const [tableStorageKey, table] of Object.entries(input.document.tables)) {
    const projectedTable = input.projectedTables[tableStorageKey];
    projectedTableColumnOrdinals.set(
      tableStorageKey,
      table.columns.map((_column, sourceColumnOrdinal) => projectedTable
        ? getProjectedTableColumnOrdinal(
            table,
            projectedTable,
            sourceColumnOrdinal,
            input.edit,
          )
        : null),
    );
  }

  const conditionalFormatOrdinals = new Map<string, readonly (number | null)[]>();
  const dataValidationOrdinals = new Map<string, readonly (number | null)[]>();
  const getConditionalFormatOrdinal = (
    sheetStorageKey: string,
    sourceRuleOrdinal: number,
  ): number | null => {
    let ordinals = conditionalFormatOrdinals.get(sheetStorageKey);
    if (!ordinals) {
      let projectedOrdinal = 0;
      ordinals = normalizeConditionalFormatRules(
        input.document.sheets[sheetStorageKey]?.conditionalFormats,
        { functionRegistry: input.functionRegistry },
      )
        .map((rule) => {
          const survives = getProjectedRanges(
            sheetStorageKey,
            rule.ranges,
            input.edit,
          ).length > 0;
          if (!survives) return null;
          const ordinal = projectedOrdinal;
          projectedOrdinal += 1;
          return ordinal;
        });
      conditionalFormatOrdinals.set(sheetStorageKey, ordinals);
    }
    return ordinals[sourceRuleOrdinal] ?? null;
  };
  const getDataValidationOrdinal = (
    sheetStorageKey: string,
    sourceRuleOrdinal: number,
  ): number | null => {
    let ordinals = dataValidationOrdinals.get(sheetStorageKey);
    if (!ordinals) {
      let projectedOrdinal = 0;
      ordinals = (input.document.sheets[sheetStorageKey]?.dataValidationRules ?? [])
        .map((rule) => {
          const survives = transformDataValidationRanges([rule], (bounds) => {
            if (sheetStorageKey !== input.edit.targetSheetId) return bounds;
            const projectedRange = transformRangeForStructuralEdit({
              start: bounds.topLeft,
              end: bounds.bottomRight,
            }, input.edit);
            return projectedRange ? normalizeBounds(projectedRange) : null;
          })?.length === 1;
          if (!survives) return null;
          const ordinal = projectedOrdinal;
          projectedOrdinal += 1;
          return ordinal;
        });
      dataValidationOrdinals.set(sheetStorageKey, ordinals);
    }
    return ordinals[sourceRuleOrdinal] ?? null;
  };

  const conditionalFormatRewrites = new Map<string, Map<number, Map<number, string>>>();
  const dataValidationRewrites = new Map<string, Map<number, Map<number, string>>>();
  const recordRuleRewrite = (
    target: Map<string, Map<number, Map<number, string>>>,
    sheetStorageKey: string,
    projectedRuleOrdinal: number,
    slot: number,
    formula: string,
  ): void => {
    const byRule = target.get(sheetStorageKey) ?? new Map<number, Map<number, string>>();
    target.set(sheetStorageKey, byRule);
    const bySlot = byRule.get(projectedRuleOrdinal) ?? new Map<number, string>();
    byRule.set(projectedRuleOrdinal, bySlot);
    bySlot.set(slot, formula);
  };

  let hasConflict = false;
  let changedFormulaOwners = 0;
  const project = (
    formula: string,
    hostSheetName: string,
    contexts: readonly StructuredReferenceContext[] | "dynamic",
    alreadyProjectedFormula?: string,
  ): ProjectedStructuredReferenceFormulaDisposition => projectFormula(formula, {
    alreadyProjectedFormula,
    contexts,
    currentTables: input.document.tables,
    edit: input.edit,
    hostSheetName,
    invalidations: input.invalidations,
    locale: input.locale,
    decimalSeparator: input.decimalSeparator,
    projectedTables: input.projectedTables,
  });

  for (const owner of input.ownerIndex.owners) {
    if (owner.kind === "cell") {
      const sheet = input.document.sheets[owner.sheetStorageKey];
      if (!sheet) continue;
      const coord = parseKey(owner.sourceCoordKey);
      const projectedRange = owner.sheetStorageKey === input.edit.targetSheetId
        ? transformRangeForStructuralEdit({ start: coord, end: coord }, input.edit)
        : { start: coord, end: coord };
      if (!projectedRange) continue;
      const projectedCoord = projectedRange.start;
      const disposition = project(owner.formula, sheet.name, [{
        tables: input.projectedTables,
        currentSheetId: owner.sheetStorageKey,
        currentCell: projectedCoord,
      }]);
      if (disposition.kind === "conflict") {
        hasConflict = true;
      } else if (disposition.kind === "rewrite") {
        changedFormulaOwners += 1;
        patches.push({
          kind: "cell",
          sheetStorageKey: owner.sheetStorageKey,
          projectedCoordKey: cellKey(projectedCoord.row, projectedCoord.col),
          formula: disposition.formula,
        });
      }
      continue;
    }

    if (owner.kind === "name") {
      const namedRange = input.document.namedRanges[owner.storageKey];
      if (!namedRange) continue;
      const hostSheetName = input.document.sheets[namedRange.sheetId]?.name
        ?? input.edit.targetSheetName;
      const disposition = project(owner.formula, hostSheetName, "dynamic");
      if (disposition.kind === "conflict") {
        hasConflict = true;
      } else if (disposition.kind === "rewrite") {
        changedFormulaOwners += 1;
        patches.push({
          kind: "name",
          storageKey: owner.storageKey,
          formula: disposition.formula,
        });
      }
      continue;
    }

    if (owner.kind === "table") {
      const table = input.document.tables[owner.tableStorageKey];
      const projectedTable = input.projectedTables[owner.tableStorageKey];
      const projectedColumnOrdinal = projectedTableColumnOrdinals
        .get(owner.tableStorageKey)?.[owner.sourceColumnOrdinal] ?? null;
      const hostSheetName = table
        ? input.document.sheets[table.sheetId]?.name
        : undefined;
      if (!table || !projectedTable || projectedColumnOrdinal === null || !hostSheetName) {
        continue;
      }
      const disposition = project(owner.formula, hostSheetName, [fixedTableContext(
        projectedTable,
        projectedColumnOrdinal,
        owner.slot,
        input.projectedTables,
      )]);
      if (disposition.kind === "conflict") {
        hasConflict = true;
      } else if (disposition.kind === "rewrite") {
        changedFormulaOwners += 1;
        patches.push({
          kind: "table",
          tableStorageKey: owner.tableStorageKey,
          projectedColumnOrdinal,
          slot: owner.slot,
          formula: disposition.formula,
        });
      }
      continue;
    }

    const sheet = input.document.sheets[owner.sheetStorageKey];
    const projectedRuleOrdinal = owner.kind === "conditionalFormat"
      ? getConditionalFormatOrdinal(owner.sheetStorageKey, owner.sourceRuleOrdinal)
      : getDataValidationOrdinal(owner.sheetStorageKey, owner.sourceRuleOrdinal);
    if (!sheet || projectedRuleOrdinal === null) continue;
    const projectedRule = owner.kind === "conditionalFormat"
      ? input.projectedSheets[owner.sheetStorageKey]
          ?.conditionalFormats?.[projectedRuleOrdinal]
      : input.projectedSheets[owner.sheetStorageKey]
          ?.dataValidationRules?.[projectedRuleOrdinal];
    if (!projectedRule) continue;
    const contexts = getProjectedRuleContexts(
      owner.sheetStorageKey,
      projectedRule.ranges,
      input.projectedTables,
    );
    let projectedFormula: string | undefined;
    let projectedSlot = 0;
    const captureProjectedFormula = (formula: string): string => {
      if (projectedSlot === owner.slot) projectedFormula = formula;
      projectedSlot += 1;
      return formula;
    };
    if (owner.kind === "conditionalFormat") {
      rewriteConditionalFormatConditionFormulas(
        projectedRule.condition as ConditionalFormatRule["condition"],
        captureProjectedFormula,
      );
    } else {
      rewriteDataValidationConditionFormulas(
        projectedRule.condition as DataValidationRule["condition"],
        captureProjectedFormula,
      );
    }
    const disposition = project(
      owner.formula,
      sheet.name,
      contexts,
      projectedFormula,
    );
    if (disposition.kind === "conflict") {
      hasConflict = true;
    } else if (disposition.kind === "rewrite") {
      changedFormulaOwners += 1;
      recordRuleRewrite(
        owner.kind === "conditionalFormat"
          ? conditionalFormatRewrites
          : dataValidationRewrites,
        owner.sheetStorageKey,
        projectedRuleOrdinal,
        owner.slot,
        disposition.formula,
      );
    }
  }

  for (const [sheetStorageKey, byRule] of conditionalFormatRewrites) {
    for (const [projectedRuleOrdinal, bySlot] of byRule) {
      const rule = input.projectedSheets[sheetStorageKey]
        ?.conditionalFormats?.[projectedRuleOrdinal];
      if (!rule) continue;
      let slot = 0;
      const condition = rewriteConditionalFormatConditionFormulas(
        rule.condition,
        (formula) => {
          const rewritten = bySlot.get(slot);
          slot += 1;
          return rewritten ?? formula;
        },
      );
      patches.push({
        kind: "conditionalFormat",
        sheetStorageKey,
        projectedRuleOrdinal,
        condition,
      });
    }
  }
  for (const [sheetStorageKey, byRule] of dataValidationRewrites) {
    for (const [projectedRuleOrdinal, bySlot] of byRule) {
      const rule = input.projectedSheets[sheetStorageKey]
        ?.dataValidationRules?.[projectedRuleOrdinal];
      if (!rule) continue;
      let slot = 0;
      const condition = rewriteDataValidationConditionFormulas(
        rule.condition,
        (formula) => {
          const rewritten = bySlot.get(slot);
          slot += 1;
          return rewritten ?? formula;
        },
      );
      patches.push({
        kind: "dataValidation",
        sheetStorageKey,
        projectedRuleOrdinal,
        condition,
      });
    }
  }

  return bindProjectedMutationPlanSourceDocument({
    sourceRuntimeIdentity: input.sourceRuntimeIdentity,
    sourceRuntimeRevision: input.sourceRuntimeRevision,
    edit: Object.freeze({ ...input.edit }),
    beforeDocument: input.document,
    projectedTables: input.projectedTables,
    projectedTableColumnOrdinals,
    invalidations: input.invalidations,
    patches,
    hasConflict,
    work: {
      indexedFormulaOwnersVisited: input.ownerIndex.owners.length,
      changedFormulaOwners,
      ownerIndexCacheHit: input.ownerIndexCacheHit,
    },
  }, input.sourceDocumentIdentity);
}

export function applyProjectedStructuredReferenceMutationPlan(
  document: SpreadsheetDocumentState,
  plan: ProjectedStructuredReferenceMutationPlan,
): Array<{ sheetId: string; coord: CellCoord }> {
  const changedCells: Array<{ sheetId: string; coord: CellCoord }> = [];

  for (const patch of plan.patches) {
    if (patch.kind === "cell") {
      const cell = document.sheets[patch.sheetStorageKey]
        ?.cells[patch.projectedCoordKey];
      if (!cell || cell.input === patch.formula) continue;
      cell.input = patch.formula;
      changedCells.push({
        sheetId: patch.sheetStorageKey,
        coord: parseKey(patch.projectedCoordKey),
      });
      continue;
    }
    if (patch.kind === "name") {
      const namedRange = document.namedRanges[patch.storageKey];
      if (namedRange) namedRange.refersTo = patch.formula;
      continue;
    }
    if (patch.kind === "table") {
      const column = document.tables[patch.tableStorageKey]
        ?.columns[patch.projectedColumnOrdinal];
      if (!column) continue;
      if (patch.slot === "calculated") {
        column.calculatedFormula = patch.formula;
      } else if (column.total) {
        column.total = { ...column.total, customFormula: patch.formula };
      }
      continue;
    }
    if (patch.kind === "conditionalFormat") {
      const sheet = document.sheets[patch.sheetStorageKey];
      const rule = sheet?.conditionalFormats?.[patch.projectedRuleOrdinal];
      if (sheet?.conditionalFormats && rule) {
        sheet.conditionalFormats[patch.projectedRuleOrdinal] = cloneConditionalFormatRule({
          ...rule,
          condition: patch.condition,
        });
      }
      continue;
    }
    const sheet = document.sheets[patch.sheetStorageKey];
    const rule = sheet?.dataValidationRules?.[patch.projectedRuleOrdinal];
    if (sheet?.dataValidationRules && rule) {
      sheet.dataValidationRules[patch.projectedRuleOrdinal] = cloneDataValidationRule({
        ...rule,
        condition: patch.condition,
      });
    }
  }

  return changedCells;
}
