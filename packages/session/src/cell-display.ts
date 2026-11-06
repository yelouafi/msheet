import type { DeepReadonly } from "@msheet/core/readonly";
import { isError } from "@msheet/core/errors";
import { isNumericValue } from "@msheet/core/numeric";
import type { DateOrderPreference } from "@msheet/core/temporal";
import type { CellData, CellValue } from "@msheet/core/types";

import {
  DISPLAY_FORMAT_PLAIN_TEXT,
  formatCellDisplay as resolveCellDisplay,
  type FormattedCellDisplay,
} from "@msheet/formula/display-format";

const DISPLAY_CACHE_LIMIT = 4096;

interface DisplayCacheNode {
  children: Map<string, DisplayCacheNode>;
  value?: DisplayCacheEntry;
}

interface DisplayCachePathSegment {
  node: DisplayCacheNode;
  key: string;
}

interface DisplayCacheEntry {
  result: FormattedCellDisplay;
  leaf: DisplayCacheNode;
  path: DisplayCachePathSegment[];
  older?: DisplayCacheEntry;
  newer?: DisplayCacheEntry;
}

const displayCacheRoot: DisplayCacheNode = {
  children: new Map(),
};
let displayCacheSize = 0;
let oldestDisplayCacheEntry: DisplayCacheEntry | undefined;
let newestDisplayCacheEntry: DisplayCacheEntry | undefined;

export const EMPTY_CELL_DISPLAY: FormattedCellDisplay = Object.freeze({ text: "" });
export type CellDisplayResolver = (
  cell: DeepReadonly<CellData> | undefined,
) => FormattedCellDisplay;
export type { FormattedCellDisplay };

function getCellValueCacheToken(value: CellValue): string {
  if (value === null || value === undefined) return "null";
  if (typeof value === "string") return `s:${value}`;
  if (typeof value === "boolean") return `b:${value ? "1" : "0"}`;
  if (isError(value)) return `e:${value.toString()}`;
  if (isNumericValue(value)) return `n:${value.value}`;
  return `u:${String(value)}`;
}

function getDisplayCacheNode(
  node: DisplayCacheNode,
  key: string,
): DisplayCacheNode | undefined {
  return node.children.get(key);
}

function getOrCreateDisplayCacheNode(
  node: DisplayCacheNode,
  key: string,
  path: DisplayCachePathSegment[],
): DisplayCacheNode {
  path.push({ node, key });
  const existing = node.children.get(key);
  if (existing) return existing;

  const child: DisplayCacheNode = { children: new Map() };
  node.children.set(key, child);
  return child;
}

function unlinkDisplayCacheEntry(entry: DisplayCacheEntry): void {
  if (entry.older) {
    entry.older.newer = entry.newer;
  } else {
    oldestDisplayCacheEntry = entry.newer;
  }

  if (entry.newer) {
    entry.newer.older = entry.older;
  } else {
    newestDisplayCacheEntry = entry.older;
  }

  entry.older = undefined;
  entry.newer = undefined;
}

function linkDisplayCacheEntry(entry: DisplayCacheEntry): void {
  entry.older = newestDisplayCacheEntry;
  entry.newer = undefined;

  if (newestDisplayCacheEntry) {
    newestDisplayCacheEntry.newer = entry;
  } else {
    oldestDisplayCacheEntry = entry;
  }

  newestDisplayCacheEntry = entry;
}

function touchDisplayCacheEntry(entry: DisplayCacheEntry): void {
  if (newestDisplayCacheEntry === entry) return;
  unlinkDisplayCacheEntry(entry);
  linkDisplayCacheEntry(entry);
}

function pruneDisplayCachePath(path: DisplayCachePathSegment[]): void {
  for (let index = path.length - 1; index >= 0; index--) {
    const { node, key } = path[index];
    const child = node.children.get(key);
    if (!child || child.value || child.children.size > 0) {
      break;
    }
    node.children.delete(key);
  }
}

function evictOldestDisplayCacheEntry(): void {
  const entry = oldestDisplayCacheEntry;
  if (!entry) return;

  unlinkDisplayCacheEntry(entry);
  entry.leaf.value = undefined;
  pruneDisplayCachePath(entry.path);
  displayCacheSize--;
}

function getCachedDisplayEntry(
  localeKey: string,
  functionLanguageKey: string,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
  thousandsSeparator: string,
  input: string,
  displayFormat: string,
  valueToken: string,
): DisplayCacheEntry | undefined {
  let node = getDisplayCacheNode(displayCacheRoot, localeKey);
  if (!node) return undefined;

  node = getDisplayCacheNode(node, functionLanguageKey);
  if (!node) return undefined;

  node = getDisplayCacheNode(node, dateOrderPreference);
  if (!node) return undefined;

  node = getDisplayCacheNode(node, decimalSeparator);
  if (!node) return undefined;

  node = getDisplayCacheNode(node, thousandsSeparator);
  if (!node) return undefined;

  node = getDisplayCacheNode(node, input);
  if (!node) return undefined;

  node = getDisplayCacheNode(node, displayFormat);
  if (!node) return undefined;

  node = getDisplayCacheNode(node, valueToken);
  return node?.value;
}

function cacheDisplayResult(
  localeKey: string,
  functionLanguageKey: string,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
  thousandsSeparator: string,
  input: string,
  displayFormat: string,
  valueToken: string,
  result: FormattedCellDisplay,
): FormattedCellDisplay {
  while (displayCacheSize >= DISPLAY_CACHE_LIMIT) {
    evictOldestDisplayCacheEntry();
  }

  const path: DisplayCachePathSegment[] = [];
  let node = getOrCreateDisplayCacheNode(displayCacheRoot, localeKey, path);
  node = getOrCreateDisplayCacheNode(node, functionLanguageKey, path);
  node = getOrCreateDisplayCacheNode(node, dateOrderPreference, path);
  node = getOrCreateDisplayCacheNode(node, decimalSeparator, path);
  node = getOrCreateDisplayCacheNode(node, thousandsSeparator, path);
  node = getOrCreateDisplayCacheNode(node, input, path);
  node = getOrCreateDisplayCacheNode(node, displayFormat, path);
  node = getOrCreateDisplayCacheNode(node, valueToken, path);

  if (node.value) {
    node.value.result = result;
    touchDisplayCacheEntry(node.value);
    return result;
  }

  const entry: DisplayCacheEntry = {
    result,
    leaf: node,
    path,
  };
  node.value = entry;
  linkDisplayCacheEntry(entry);
  displayCacheSize++;
  return result;
}

function resetDisplayCache(): void {
  displayCacheRoot.children.clear();
  displayCacheSize = 0;
  oldestDisplayCacheEntry = undefined;
  newestDisplayCacheEntry = undefined;
}

export function __resetDisplayCacheForTests(): void {
  resetDisplayCache();
}

export function createCellDisplayResolver(
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
  functionLanguage?: string,
): CellDisplayResolver {
  const localCache = new WeakMap<object, FormattedCellDisplay>();

  return (cell) => {
    if (!cell) return EMPTY_CELL_DISPLAY;

    const cached = localCache.get(cell);
    if (cached) return cached;

    const display = formatCellDisplay(
      cell,
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
      functionLanguage,
    );
    localCache.set(cell, display);
    return display;
  };
}

export function formatCellDisplay(
  cell: DeepReadonly<CellData> | undefined,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
  functionLanguage?: string,
): FormattedCellDisplay {
  if (!cell) {
    return EMPTY_CELL_DISPLAY;
  }

  const localeKey = locale ?? "";
  const functionLanguageKey = functionLanguage ?? "";
  const displayFormat = cell.format?.displayFormat ?? "";
  const valueToken = `${cell.source?.kind === "temporal" ? cell.source.temporalKind : "scalar"}:${getCellValueCacheToken(cell.value)}`;
  const cached = getCachedDisplayEntry(
    localeKey,
    functionLanguageKey,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    cell.input,
    displayFormat,
    valueToken,
  );
  if (cached) {
    touchDisplayCacheEntry(cached);
    return cached.result;
  }

  return cacheDisplayResult(
    localeKey,
    functionLanguageKey,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    cell.input,
    displayFormat,
    valueToken,
    resolveCellDisplay(
      cell,
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
      functionLanguage,
    ),
  );
}

export function isCellErrorValue(cell: DeepReadonly<CellData> | undefined): boolean {
  return !!cell?.value && isError(cell.value);
}

type CellDisplayAlignmentInput = {readonly input?: string; readonly value: unknown; readonly format?: DeepReadonly<CellData["format"]>};

/** Spreadsheet alignment facts; consumers that only support textAlign centre within the cell. */
export function getCellDisplayAlignment(cell: CellDisplayAlignmentInput | undefined): {
  textAlign: "left" | "center" | "right"; centerAcrossSelection: boolean;
} {
  const align = cell?.format?.align, centerAcrossSelection = align === "centerAcrossSelection";
  return {centerAcrossSelection, textAlign: align === "centerAcrossSelection" ? "center" : align
    ?? (cell?.format?.displayFormat === DISPLAY_FORMAT_PLAIN_TEXT ? "left" : isNumericValue(cell?.value) ? "right" : "left")};
}

export function getCellDisplayTextAlign(cell: CellDisplayAlignmentInput | undefined): "left" | "center" | "right" {
  return getCellDisplayAlignment(cell).textAlign;
}

export function getCellDisplayTextColor(
  cell: DeepReadonly<CellData> | undefined,
  display: FormattedCellDisplay = EMPTY_CELL_DISPLAY,
  fallback = "inherit",
): string {
  if (isCellErrorValue(cell)) return "#cc0000";
  const color = display.color ?? cell?.format?.textColor ?? fallback;
  if (typeof color !== "string") throw new TypeError("Display colors require an effective concrete format.");
  return color;
}

export function formatCellValue(
  cell: DeepReadonly<CellData> | undefined,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
  functionLanguage?: string,
): string {
  return formatCellDisplay(
    cell,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    functionLanguage,
  ).text;
}

export function getCellDisplayColor(
  cell: DeepReadonly<CellData> | undefined,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
  functionLanguage?: string,
): string | undefined {
  return formatCellDisplay(
    cell,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    functionLanguage,
  ).color;
}
