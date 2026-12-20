import type {WorkbookLibraryEntry} from "../browser-persistence/workbook-library";
import {workbookLibraryLabel} from "./workbook-library-label";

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

/** How many other workbooks File > Open recent lists. */
export const RECENT_WORKBOOK_LIMIT = 8;

/** The library's rows for `entries`, labelled as the library shows them. */
export const libraryEntryRows = (entries: readonly WorkbookLibraryEntry[], untitled: string): WorkbookLibraryRow[] =>
  entries.map(entry => ({entry, label: workbookLibraryLabel(entry, untitled), originalFileName: originalFileName(entry)}));

/** File > Open recent: the most recently saved workbooks other than the current one, newest first. */
export const recentWorkbookRows = (entries: readonly WorkbookLibraryEntry[], activeId: string, untitled: string, language: string) =>
  libraryRows(libraryEntryRows(entries.filter(entry => entry.id !== activeId), untitled), "", DEFAULT_LIBRARY_SORT, language).slice(0, RECENT_WORKBOOK_LIMIT);

/**
 * Formats a last-saved time in the display language as the Workbooks table does (medium date, short time, or medium
 * time with `seconds`); a time outside the date range shows as "—". With `nowYear`, a time in that year drops the year.
 */
export function libraryTimeFormat(language: string, {seconds = false, nowYear}: {seconds?: boolean; nowYear?: number} = {}): (time: number) => string {
  const dates = new Intl.DateTimeFormat(language, {dateStyle: "medium", timeStyle: seconds ? "medium" : "short"});
  return time => {
    if (!Number.isFinite(new Date(time).getTime())) return "—";
    if (nowYear === undefined || new Date(time).getFullYear() !== nowYear) return dates.format(time);
    // The year and the separator joining it to the date ("Dec 14, 2026, 9:18 AM" → "Dec 14, 9:18 AM").
    const parts = dates.formatToParts(time), year = parts.findIndex(part => part.type === "year");
    const separator = year === 0 ? 1 : year - 1;
    // formatToParts can space the day period with U+202F where format uses a plain space: keep the table's spacing.
    return parts.filter((_, index) => index !== year && index !== separator).map(part => part.value).join("").replace(/\u202f/g, " ");
  };
}

/** A File > Open recent row: the library label and a last-saved line telling it apart from the other rows. */
export interface RecentWorkbookItem {entry: WorkbookLibraryEntry; label: string; description: string}

/**
 * The File > Open recent rows: last saved without the year when it is `now`'s year; rows that would still read alike
 * (same label and time) show seconds, and then the original file name when they have one.
 */
export function recentWorkbookItems(entries: readonly WorkbookLibraryEntry[], activeId: string, untitled: string, language: string, now: number): RecentWorkbookItem[] {
  const nowYear = new Date(now).getFullYear(), minutes = libraryTimeFormat(language, {nowYear}), seconds = libraryTimeFormat(language, {nowYear, seconds: true});
  const alike = (items: readonly {label: string; description: string}[], item: {label: string; description: string}) =>
    items.filter(other => other.label === item.label && other.description === item.description).length > 1;
  const rows = recentWorkbookRows(entries, activeId, untitled, language);
  const first = rows.map(row => ({...row, description: minutes(row.entry.updatedAt)}));
  const second = first.map(row => alike(first, row) ? {...row, description: seconds(row.entry.updatedAt)} : row);
  return second.map(({entry, label, description, originalFileName: fileName}) => ({entry, label,
    description: alike(second, {label, description}) && fileName ? `${description} · ${fileName}` : description}));
}
