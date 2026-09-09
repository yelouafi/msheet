import type { NumericBackend } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import type { ResolvedPivotSourceField } from "./source";
import type {
  PivotFieldId,
  PivotMeasureId,
  PivotMemberReference,
  PivotResult,
  PivotResultCell,
  PivotSemanticCoordinates,
} from "./types";
import {
  clonePivotCellValue,
  createPivotCellValueKey,
} from "./value";

export interface PivotSemanticLookupItem {
  fieldId: PivotFieldId;
  item: CellValue;
}

/**
 * Immutable, revision-scoped access to a PivotTable's semantic result.
 *
 * The mutable maps used by the implementation are deliberately hidden. Public
 * collection results are frozen, and result cells are cloned before they leave
 * the index, so consumers cannot mutate the published lookup structures.
 */
export interface PivotSemanticLookupIndex {
  readonly axisFieldIds: readonly PivotFieldId[];
  readonly locale: string | undefined;
  readonly numericBackendId: string;
  readonly semanticCellCount: number;
  findAxisFieldIdsByName(name: string): readonly PivotFieldId[];
  findMeasureIdsByCaption(caption: string): readonly PivotMeasureId[];
  findMeasureIdsBySourceFieldName(name: string): readonly PivotMeasureId[];
  hasItem(fieldId: PivotFieldId, item: CellValue): boolean;
  findCells(
    measureId: PivotMeasureId,
    items: readonly PivotSemanticLookupItem[],
  ): readonly PivotResultCell[];
  supports(locale: string | undefined, numericBackend: NumericBackend): boolean;
}

interface MeasureCellIndex {
  byFieldId: Map<PivotFieldId, Map<string, number[]>>;
  byMemberCount: Map<number, number[]>;
}

export interface CreatePivotSemanticLookupIndexOptions {
  locale?: string;
  numericBackend: NumericBackend;
}

export function createPivotSemanticLookupIndex(
  result: PivotResult,
  sourceFields: readonly ResolvedPivotSourceField[],
  options: CreatePivotSemanticLookupIndexOptions,
): PivotSemanticLookupIndex {
  return new PivotSemanticLookupIndexImpl(result, sourceFields, options);
}

class PivotSemanticLookupIndexImpl implements PivotSemanticLookupIndex {
  readonly axisFieldIds: readonly PivotFieldId[];
  readonly locale: string | undefined;
  readonly numericBackendId: string;
  readonly semanticCellCount: number;

  readonly #axisFieldIdsByName = new Map<string, readonly PivotFieldId[]>();
  readonly #cellIndexByMeasureId = new Map<PivotMeasureId, MeasureCellIndex>();
  readonly #measureIdsByCaption = new Map<string, readonly PivotMeasureId[]>();
  readonly #measureIdsBySourceFieldName = new Map<
    string,
    readonly PivotMeasureId[]
  >();
  readonly #memberItemKeysByFieldId = new Map<PivotFieldId, Set<string>>();
  readonly #numericBackend: NumericBackend;
  readonly #semanticCells: readonly PivotResultCell[];

  constructor(
    result: PivotResult,
    sourceFields: readonly ResolvedPivotSourceField[],
    options: CreatePivotSemanticLookupIndexOptions,
  ) {
    this.locale = options.locale;
    this.numericBackendId = options.numericBackend.id;
    this.#numericBackend = options.numericBackend;
    this.#semanticCells = Object.freeze([...result.cells, ...result.groupCells].map(clonePivotResultCell));
    this.semanticCellCount = this.#semanticCells.length;

    const axisFieldIds = new Set<PivotFieldId>();
    for (const cell of this.#semanticCells) {
      forEachCoordinateMember(cell.coordinates, (member) => {
        axisFieldIds.add(member.fieldId);
        let itemKeys = this.#memberItemKeysByFieldId.get(member.fieldId);
        if (!itemKeys) {
          itemKeys = new Set();
          this.#memberItemKeysByFieldId.set(member.fieldId, itemKeys);
        }
        itemKeys.add(this.createItemKey(member.value));
        itemKeys.add(this.createItemKey(member.displayValue));
      });
    }
    this.axisFieldIds = Object.freeze([...axisFieldIds]);

    for (const field of sourceFields) {
      if (!axisFieldIds.has(field.id)) continue;
      appendFrozenLookupValue(
        this.#axisFieldIdsByName,
        normalizeName(field.name, this.locale),
        field.id,
      );
    }

    for (const measure of result.measures) {
      appendFrozenLookupValue(
        this.#measureIdsByCaption,
        normalizeName(measure.caption, this.locale),
        measure.id,
      );
      const sourceField = sourceFields.find(
        (field) => field.id === measure.sourceFieldId,
      );
      if (sourceField) {
        appendFrozenLookupValue(
          this.#measureIdsBySourceFieldName,
          normalizeName(sourceField.name, this.locale),
          measure.id,
        );
      }
    }

    this.#semanticCells.forEach((cell, cellIndex) => {
      let measureIndex = this.#cellIndexByMeasureId.get(
        cell.coordinates.measureId,
      );
      if (!measureIndex) {
        measureIndex = {
          byFieldId: new Map(),
          byMemberCount: new Map(),
        };
        this.#cellIndexByMeasureId.set(
          cell.coordinates.measureId,
          measureIndex,
        );
      }

      const memberCount = coordinateMemberCount(cell.coordinates);
      appendLookupValue(measureIndex.byMemberCount, memberCount, cellIndex);
      forEachCoordinateMember(cell.coordinates, (member) => {
        let byItemKey = measureIndex!.byFieldId.get(member.fieldId);
        if (!byItemKey) {
          byItemKey = new Map();
          measureIndex!.byFieldId.set(member.fieldId, byItemKey);
        }
        const itemKeys = new Set([
          this.createItemKey(member.value),
          this.createItemKey(member.displayValue),
        ]);
        for (const itemKey of itemKeys) {
          appendLookupValue(byItemKey, itemKey, cellIndex);
        }
      });
    });

    Object.freeze(this);
  }

  findAxisFieldIdsByName(name: string): readonly PivotFieldId[] {
    return this.#axisFieldIdsByName.get(normalizeName(name, this.locale))
      ?? EMPTY_IDS;
  }

  findMeasureIdsByCaption(caption: string): readonly PivotMeasureId[] {
    return this.#measureIdsByCaption.get(normalizeName(caption, this.locale))
      ?? EMPTY_IDS;
  }

  findMeasureIdsBySourceFieldName(name: string): readonly PivotMeasureId[] {
    return this.#measureIdsBySourceFieldName.get(normalizeName(name, this.locale))
      ?? EMPTY_IDS;
  }

  hasItem(fieldId: PivotFieldId, item: CellValue): boolean {
    return this.#memberItemKeysByFieldId.get(fieldId)
      ?.has(this.createItemKey(item)) ?? false;
  }

  findCells(
    measureId: PivotMeasureId,
    items: readonly PivotSemanticLookupItem[],
  ): readonly PivotResultCell[] {
    const measureIndex = this.#cellIndexByMeasureId.get(measureId);
    if (!measureIndex) return EMPTY_CELLS;

    const itemKeyByFieldId = new Map(
      items.map((item) => [item.fieldId, this.createItemKey(item.item)]),
    );
    let candidates = measureIndex.byMemberCount.get(itemKeyByFieldId.size);
    if (!candidates) return EMPTY_CELLS;

    for (const [fieldId, itemKey] of itemKeyByFieldId) {
      const itemCandidates = measureIndex.byFieldId.get(fieldId)?.get(itemKey);
      if (!itemCandidates) return EMPTY_CELLS;
      if (itemCandidates.length < candidates.length) candidates = itemCandidates;
    }

    const matches = new Map<string, PivotResultCell>();
    for (const cellIndex of candidates) {
      const cell = this.#semanticCells[cellIndex];
      if (
        !cell
        || cell.coordinates.measureId !== measureId
        || coordinateMemberCount(cell.coordinates) !== itemKeyByFieldId.size
        || !coordinatesMatchItems(
          cell.coordinates,
          itemKeyByFieldId,
          (value) => this.createItemKey(value),
        )
      ) {
        continue;
      }
      matches.set(
        createCoordinatesKey(cell.coordinates),
        clonePivotResultCell(cell),
      );
    }
    return Object.freeze([...matches.values()]);
  }

  supports(
    locale: string | undefined,
    numericBackend: NumericBackend,
  ): boolean {
    return locale === this.locale && numericBackend.id === this.numericBackendId;
  }

  private createItemKey(value: CellValue): string {
    return typeof value === "string"
      ? `text:${normalizeText(value, this.locale)}`
      : createPivotCellValueKey(value, this.#numericBackend);
  }
}

const EMPTY_IDS = Object.freeze([]) as readonly string[];
const EMPTY_CELLS = Object.freeze([]) as readonly PivotResultCell[];

function appendLookupValue<Key, Value>(
  lookup: Map<Key, Value[]>,
  key: Key,
  value: Value,
): void {
  const values = lookup.get(key);
  if (values) {
    values.push(value);
  } else {
    lookup.set(key, [value]);
  }
}

function appendFrozenLookupValue<Key, Value>(
  lookup: Map<Key, readonly Value[]>,
  key: Key,
  value: Value,
): void {
  lookup.set(key, Object.freeze([...(lookup.get(key) ?? []), value]));
}

function normalizeText(value: string, locale?: string): string {
  return locale
    ? value.toLocaleLowerCase(locale)
    : value.toLocaleLowerCase();
}

function normalizeName(value: string, locale?: string): string {
  return normalizeText(value.trim(), locale);
}

function coordinateMemberCount(coordinates: PivotSemanticCoordinates): number {
  return coordinates.row.length + coordinates.column.length;
}

function forEachCoordinateMember(
  coordinates: PivotSemanticCoordinates,
  callback: (member: PivotMemberReference) => void,
): void {
  coordinates.row.forEach(callback);
  coordinates.column.forEach(callback);
}

function coordinatesMatchItems(
  coordinates: PivotSemanticCoordinates,
  itemKeyByFieldId: ReadonlyMap<PivotFieldId, string>,
  createItemKey: (value: CellValue) => string,
): boolean {
  let matches = true;
  forEachCoordinateMember(coordinates, (member) => {
    const itemKey = itemKeyByFieldId.get(member.fieldId);
    if (
      itemKey === undefined
      || (
        createItemKey(member.value) !== itemKey
        && createItemKey(member.displayValue) !== itemKey
      )
    ) {
      matches = false;
    }
  });
  return matches;
}

function createCoordinatesKey(coordinates: PivotSemanticCoordinates): string {
  return JSON.stringify([
    coordinates.measureId,
    coordinates.row.map((member) => member.memberId),
    coordinates.column.map((member) => member.memberId),
  ]);
}

function clonePivotResultCell(cell: PivotResultCell): PivotResultCell {
  return {
    ...cell,
    value: clonePivotCellValue(cell.value),
    coordinates: {
      row: cell.coordinates.row.map(clonePivotMemberReference),
      column: cell.coordinates.column.map(clonePivotMemberReference),
      measureId: cell.coordinates.measureId,
    },
  };
}

function clonePivotMemberReference(
  member: PivotMemberReference,
): PivotMemberReference {
  return {
    ...member,
    value: clonePivotCellValue(member.value),
    displayValue: clonePivotCellValue(member.displayValue),
  };
}
