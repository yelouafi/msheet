import type {WorkbookLibraryEntry} from "../browser-persistence/workbook-library";

export type WorkbookLibrarySourceKind = "excel" | "msheet" | "created";
export type WorkbookLibrarySortColumn = "name" | "updated";
export interface WorkbookLibrarySort {column: WorkbookLibrarySortColumn; direction: "ascending" | "descending"}
export interface WorkbookLibraryRow {entry: WorkbookLibraryEntry; label: string; originalFileName: string | null}

export const DEFAULT_LIBRARY_SORT: WorkbookLibrarySort = {column: "updated", direction: "descending"};

/** The name of the file a workbook came from: the opened file's, else the file name it was saved under. */
export const originalFileName = (entry: Pick<WorkbookLibraryEntry, "source" | "fileName">) => entry.source?.name ?? entry.fileName;

/** Where a workbook came from, by the extension of its original file name. */
export function workbookSourceKind(fileName: string | null): WorkbookLibrarySourceKind {
  const lower = fileName?.toLowerCase() ?? "";
  return lower.endsWith(".xlsx") ? "excel" : lower.endsWith(".msheet") ? "msheet" : "created";
}

/** A stored size in kB below 1 MB, else in MB, with one decimal in the display language (decimal units). */
export function formatStoredSize(bytes: number, language: string): string {
  const kilobytes = bytes / 1000, megabytes = Math.round(kilobytes * 10) / 10 >= 1000;
  return new Intl.NumberFormat(language, {style: "unit", unit: megabytes ? "megabyte" : "kilobyte", unitDisplay: "short",
    minimumFractionDigits: 1, maximumFractionDigits: 1}).format(megabytes ? bytes / 1_000_000 : kilobytes);
}

/** Clicking a header: the same column flips direction; another column starts at its natural order (names A to Z, newest first). */
export function nextLibrarySort(current: WorkbookLibrarySort, column: WorkbookLibrarySortColumn): WorkbookLibrarySort {
  if (current.column === column) return {column, direction: current.direction === "ascending" ? "descending" : "ascending"};
  return {column, direction: column === "name" ? "ascending" : "descending"};
}

/**
 * The rows matching `query` (case-insensitive, on the label and the original file name) in `sort` order. Sorting is
 * stable over the given order, and the current workbook is not pinned.
 */
export function libraryRows(rows: readonly WorkbookLibraryRow[], query: string, sort: WorkbookLibrarySort, language: string): WorkbookLibraryRow[] {
  const needle = query.trim().toLocaleLowerCase(language);
  const matches = needle ? rows.filter(row => [row.label, row.originalFileName].some(text => text?.toLocaleLowerCase(language).includes(needle))) : [...rows];
  const collator = new Intl.Collator(language), sign = sort.direction === "ascending" ? 1 : -1;
  return matches.sort((a, b) => sign * (sort.column === "name" ? collator.compare(a.label, b.label) : a.entry.updatedAt - b.entry.updatedAt));
}
