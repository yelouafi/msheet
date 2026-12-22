import type {WorkbookCommandCatalogItem} from "./spreadsheet-ui-session";
import type {CommandFinderItem} from "./CommandFinder";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

const labels: Record<string, UiMessageKey> = {
  "workbook-color-themes": "colorThemes.title",
  "lock-cells":"protection.lockCells", "unlock-cells":"protection.unlockCells",
  "delete-note":"note.delete",
  "format-painter": "toolbar.formatPainter",
  "formula-suggestion-sum": "formulaSuggestions.autoSum", "formula-suggestion-average": "formulaSuggestions.average",
  "formula-suggestion-count": "formulaSuggestions.count", "formula-suggestion-min": "formulaSuggestions.min", "formula-suggestion-max": "formulaSuggestions.max",
  undo: "toolbar.undo", redo: "toolbar.redo", cut: "toolbar.cut", copy: "toolbar.copy", paste: "toolbar.paste",
  "activate-hyperlink": "hyperlink.open", "remove-hyperlink": "hyperlink.remove",
  "paste-special-values": "toolbar.pasteSpecial.values", "paste-special-formula": "toolbar.pasteSpecial.formulas",
  "paste-special-formats": "toolbar.pasteSpecial.formats", "paste-special-validation": "toolbar.pasteSpecial.validation",
  "paste-special-column-width": "toolbar.pasteSpecial.columnWidths",
  "format-bold": "toolbar.bold", "format-italic": "toolbar.italic", "format-underline": "toolbar.underline", "format-strikethrough": "toolbar.strikethrough",
  "align-left": "toolbar.alignLeft", "align-center": "toolbar.alignCenter", "align-right": "toolbar.alignRight",
  "align-top": "toolbar.alignTop", "align-middle": "toolbar.alignMiddle", "align-bottom": "toolbar.alignBottom",
  "wrap-wrap": "toolbar.textWrapping.wrap", "wrap-clip": "toolbar.textWrapping.clip", "wrap-overflow": "toolbar.textWrapping.overflow",
  "format-number-automatic": "toolbar.displayFormat.automatic", "format-number-plain-text": "toolbar.displayFormat.plainText",
  "format-number-number": "toolbar.displayFormat.number", "format-number-percent": "toolbar.displayFormat.percent",
  "format-number-scientific": "toolbar.displayFormat.scientific", "format-number-currency": "toolbar.displayFormat.currency",
  "format-number-currency-rounded": "toolbar.displayFormat.currencyRounded", "format-number-date": "toolbar.displayFormat.date",
  "format-number-time": "toolbar.displayFormat.time", "format-number-date-time": "toolbar.displayFormat.dateTime", "format-number-duration": "toolbar.displayFormat.duration",
  "decrease-decimal-places": "toolbar.decreaseDecimalPlaces", "increase-decimal-places": "toolbar.increaseDecimalPlaces",
  "insert-rows-above": "contextMenu.insertRowsAbove", "insert-rows-below": "contextMenu.insertRowsBelow",
  "insert-columns-left": "contextMenu.insertColumnsLeft", "insert-columns-right": "contextMenu.insertColumnsRight",
  "delete-rows": "contextMenu.deleteRows", "delete-columns": "contextMenu.deleteColumns",
  "hide-rows": "contextMenu.hideRows", "show-rows": "contextMenu.showHiddenRows", "hide-columns": "contextMenu.hideColumns", "show-columns": "contextMenu.showHiddenColumns",
  "group-rows": "contextMenu.groupRows", "ungroup-rows": "contextMenu.ungroupRows", "group-columns": "contextMenu.groupColumns", "ungroup-columns": "contextMenu.ungroupColumns",
  "insert-cells-shift-down": "cellShift.insertDown", "insert-cells-shift-right": "cellShift.insertRight",
  "delete-cells-shift-up": "cellShift.deleteUp", "delete-cells-shift-left": "cellShift.deleteLeft",
  "clear-content": "toolbar.clearContent", "clear-formatting": "toolbar.clearFormatting", "clear-all": "toolbar.clearAll",
  "fill-down": "fill.down", "fill-up": "fill.up", "fill-left": "fill.left", "fill-right": "fill.right",
  "merge-all": "toolbar.merge.selectedCells", "split-cells": "toolbar.merge.splitSelection",
  "merge-horizontal": "toolbar.merge.horizontal", "merge-vertical": "toolbar.merge.vertical",
  "view-freeze-panes": "toolbar.freezePanes", "view-freeze-top-row": "toolbar.freezeTopRow",
  "view-freeze-first-column": "toolbar.freezeFirstColumn", "view-unfreeze": "toolbar.unfreezePanes", "view-gridlines": "toolbar.gridlines",
  "create-filter": "contextMenu.createFilter", "clear-filter": "contextMenu.clearFilter", "reapply-filter": "contextMenu.reapplyFilter", "trim-whitespace": "trimWhitespace.title",
  "set-print-area-from-selection": "print.area.set", "clear-print-area": "print.area.clear",
  "add-row-page-break": "print.breaks.insertRow", "add-column-page-break": "print.breaks.insertColumn", "clear-page-breaks": "print.breaks.clear",
  "set-repeat-title-rows": "print.titles.setRows", "set-repeat-title-columns": "print.titles.setColumns",
  "clear-repeat-titles": "print.titles.clear", "clear-headers-footers": "print.headerFooter.clear",
};

const searchKeywords: Record<string, string> = {
  "reapply-filter": "reapply refresh rerun filter criteria",
  "format-painter": "copy formatting paint styles number format borders conditional formatting",
  "formula-suggestion-sum": "formula function sum total calculation", "formula-suggestion-average": "formula function average total calculation",
  "formula-suggestion-count": "formula function count total calculation", "formula-suggestion-min": "formula function min total calculation",
  "formula-suggestion-max": "formula function max total calculation",
  "file-new-workbook": "new blank document",
  "file-open-workbook": "open load file",
  "file-save": "store browser autosave",
  "file-save-as": "download save copy export excel xlsx msheet csv tsv file name",
  "file-make-copy": "duplicate copy browser library",
  "file-version-history": "versions restore previous older backup snapshot revert",
  "file-save-copy": "download save native msheet",
  "file-download-xlsx": "download export excel xlsx",
  "file-import-delimited": "open csv tsv",
  "file-export-csv": "download save",
  "file-export-tsv": "download save",
  "paste-special": "values formulas formatting validation transpose skip blanks add subtract multiply divide",
  "find": "search",
  "go-to": "cell reference name",
  "fill-series": "series numbers dates weekdays months text pattern step stop",
  "insert-cells": "blank cells shift down right",
  "delete-cells": "remove cells shift up left",
  "split-horizontally": "split pane horizontal top bottom",
  "split-vertically": "split pane vertical left right",
  "remove-split-panes": "remove unsplit panes",
  "view-menus": "show hide menus menu bar title header compact",
  "view-formula-bar": "show hide formula bar",
  "view-formulas": "show hide formulas",
  "view-headings": "show hide worksheet headings row column headers",
  "insert-hyperlink": "link hyperlink url email cell range named range",
  "remove-duplicates": "deduplicate unique repeated rows cleanup",
  "text-to-columns": "split delimiter quote columns cleanup destination",
  "named-range-manager": "defined names name manager scope workbook worksheet reference",
  "activate-hyperlink": "open follow activate link hyperlink",
  "remove-hyperlink": "remove delete unlink hyperlink",
  "trim-whitespace": "clean normalize leading trailing extra spaces whitespace",
  "show-rows": "unhide hidden rows", "show-columns": "unhide hidden columns",
  "group-rows": "outline rows", "group-columns": "outline columns",
  "outline-rows": "group outline levels expand collapse rows", "outline-columns": "group outline levels expand collapse columns",
  "border-style-options": "border line style thickness color",
  "text-style-options": "font family text color fill background color custom",
  "table-options": "table rename style banded header total sort convert range",
  "pivot-field-list": "pivot table fields list",
  "duplicate-object": "copy chart image slicer object",
  "cell-locking": "lock unlock cells protection",
  "view-gridlines": "show hide worksheet grid lines",
  "set-print-area-from-selection": "set define selected cells page setup",
  "clear-print-area": "clear remove page setup",
  "add-row-page-break": "insert manual row page break print",
  "add-column-page-break": "insert manual column page break print",
  "clear-page-breaks": "clear remove manual page breaks print",
  "set-repeat-title-rows": "repeat selected title rows print every page",
  "set-repeat-title-columns": "repeat selected title columns print every page",
  "clear-repeat-titles": "clear remove repeating print titles",
  "clear-headers-footers": "clear remove print headers footers page fields"
};

export function getWorkbookCommandFinderKeywords(id: string): string {
  const family = id.startsWith("fill-") && id !== "fill-series" ? `copy source edge autofill ${id.slice(5)}`
    : id.includes("-cells-shift-") ? "cells structure move blank"
    : ["view-normal", "view-page-layout", "view-page-break-preview"].includes(id) ? "worksheet page view print layout preview" : "";
  return [id.replaceAll("-", " "), searchKeywords[id] ?? "", family].join(" ").trim();
}

/** The host Paste Special entry and the catalog's paste-type variants. */
const pasteSpecialReasonIds = new Set(["paste-special", ...["values", "formula", "formats", "validation", "column-width"].map(mode => `paste-special-${mode}`)]);
/** The message for a session-supplied disabled reason, by the command it belongs to; an unknown command throws. */
export function getWorkbookDisabledReasonKey(id: string, reason: string): UiMessageKey {
  if (pasteSpecialReasonIds.has(id)) return `pasteSpecial.disabled.${reason as "editing" | "emptyClipboard"}`;
  if (id === "reapply-filter") return `filter.disabled.${reason as "editing" | "protected" | "noFilter" | "noCriteria"}`;
  if (id === "create-filter" || id === "clear-filter") return `filter.disabled.${reason as "editing" | "protected" | "calculationLimit" | "multipleRanges" | "noRange"}`;
  if (id === "text-to-columns") return `textToColumns.error.${reason as "editing" | "invalidSelection" | "multipleColumns" | "sourceTooLarge" | "mergedCells" | "emptySource"}`;
  if (id === "duplicate-object") return `object.duplicateDisabled.${reason as "noObject" | "editing" | "protected" | "unavailable"}`;
  if (id === "fill-down" || id === "fill-up" || id === "fill-left" || id === "fill-right" || id === "fill-series")
    return `fill.disabled.${reason as "editing" | "multipleRanges" | "mergedCells" | "calculationLimit" | "singleCell" | "singleRow" | "singleColumn"}`;
  if (id === "workbook-color-themes") return `colorThemes.${reason as "editing" | "worksheetProtected" | "pending"}`;
  throw new Error(`Missing disabled-reason messages for command ${id}`);
}

/** Presentation only: the session supplies identities, categories and availability. */
export function getWorkbookCommandFinderItems(items: readonly WorkbookCommandCatalogItem[], displayLanguage?: DisplayLanguageSetting): CommandFinderItem[] {
  const {t} = getUiStrings(displayLanguage);
  return items.map(item => {
    const fontSize = /^format-font-size-(\d+)$/.exec(item.id)?.[1];
    const key = labels[item.id];
    if (!key && !fontSize) throw new Error(`Missing command finder label: ${item.id}`);
    return {id: item.id, enabled: item.enabled, ...(item.disabledReason ? {disabledReason: t(getWorkbookDisabledReasonKey(item.id, item.disabledReason))} : {}), categoryLabel: t(`menu.${item.category}`),
      label: fontSize ?? t(key).replace(/\s+\([^)]*\)$/, ""),
      keywords: fontSize ? `${t("toolbar.fontSize.label")} ${fontSize}` : getWorkbookCommandFinderKeywords(item.id)};
  });
}
