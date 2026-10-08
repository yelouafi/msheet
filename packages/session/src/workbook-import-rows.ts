import type {WorkbookSnapshot} from "@msheet/workbook-runtime";

/** Resolve against the current workbook when the queued import starts. */
export function getWorkbookImportedSheetName(workbook: WorkbookSnapshot, input: string): string {
  const base = input.replace(/[\\/?:*\[\]\x00-\x1f]/g, " ").replace(/\s+/g, " ").trim()
    .slice(0, 31).replace(/^'+|'+$/g, "").trim() || "Imported";
  const names = new Set(workbook.sheets.map(sheet => sheet.name.toUpperCase()));
  if (workbook.settings.workbookName) names.add(workbook.settings.workbookName.toUpperCase());
  let name = base, index = 2;
  while (names.has(name.toUpperCase())) {
    const suffix = ` ${index++}`;
    name = base.slice(0, 31 - suffix.length) + suffix;
  }
  return name;
}
