import type { UiMessageKey } from "./ui-messages";
type SpreadsheetCommandCategory = "file" | "edit" | "view" | "insert" | "format" | "data" | "tools";

export type AppMenuNode =
  | {
      kind: "command";
      commandId: string;
      labelKey?: UiMessageKey;
    }
  | {
      kind: "separator";
    }
  | {
      kind: "submenu";
      id: string;
      labelKey: UiMessageKey;
      items: readonly AppMenuNode[];
    };

export interface AppMenuDefinition {
  category: Exclude<SpreadsheetCommandCategory, "tools">;
  items: readonly AppMenuNode[];
}

const command = (commandId: string, labelKey?: UiMessageKey): AppMenuNode => ({
  kind: "command",
  commandId,
  ...(labelKey ? { labelKey } : {}),
});

const separator = (): AppMenuNode => ({ kind: "separator" });

const submenu = (
  id: string,
  labelKey: UiMessageKey,
  items: readonly AppMenuNode[],
): AppMenuNode => ({ kind: "submenu", id, labelKey, items });

export const APP_MENU_DEFINITIONS: readonly AppMenuDefinition[] = [
  {
    category: "file",
    items: [
      command("file-new-workbook"),
      command("file-workbooks"),
      command("file-open-workbook"),
      separator(),
      command("file-import-delimited"),
      separator(),
      command("file-save-copy"),
      submenu("download", "menu.download", [
        command("file-download-xlsx"),
        command("file-export-csv"),
        command("file-export-tsv"),
      ]),
      separator(),
      submenu("page-setup", "menu.pageSetup", [
        submenu("print-area", "print.area", [
          command("set-print-area-from-selection"),
          command("clear-print-area"),
        ]),
        submenu("page-breaks", "print.breaks", [
          command("add-row-page-break"),
          command("add-column-page-break"),
          command("clear-page-breaks"),
        ]),
        submenu("repeat-titles", "print.titles", [
          command("set-repeat-title-rows"),
          command("set-repeat-title-columns"),
          command("clear-repeat-titles"),
        ]),
        submenu("headers-footers", "print.headerFooter", [
          command("clear-headers-footers"),
        ]),
      ]),
      separator(),
      command("print"),
      separator(),
      command("settings"),
    ],
  },
  {
    category: "edit",
    items: [
      command("undo"),
      command("redo"),
      separator(),
      command("cut"),
      command("copy"),
      command("paste"),
      submenu("paste-special", "menu.pasteSpecial", [
        command("paste-special-values"),
        command("paste-special-formats"),
        command("paste-special-formula"),
        command("paste-special-validation"),
        command("paste-special-column-width"),
        separator(),
        command("paste-special", "menu.morePasteOptions"),
      ]),
      submenu("clear", "menu.clear", [
        command("clear-content"),
        command("clear-formatting"),
        command("clear-all"),
      ]),
      command("duplicate-object"),
      separator(),
      submenu("find-select", "menu.findAndSelect", [
        command("find"),
        command("replace"),
        command("go-to"),
      ]),
      submenu("fill", "menu.fill", [
        command("fill-down"),
        command("fill-right"),
        command("fill-up"),
        command("fill-left"),
        separator(),
        command("fill-series"),
      ]),
      submenu("delete", "menu.delete", [
        command("delete-cells"),
        command("delete-cells-shift-up"),
        command("delete-cells-shift-left"),
        separator(),
        command("delete-rows"),
        command("delete-columns"),
      ]),
    ],
  },
  {
    category: "view",
    items: [
      submenu("view-mode", "menu.viewMode", [
        command("view-normal"),
        command("view-page-layout"),
        command("view-page-break-preview"),
      ]),
      submenu("show", "menu.show", [
        command("view-formula-bar"),
        command("view-formulas"),
        command("view-headings"),
        command("view-gridlines"),
      ]),
      submenu("freeze", "menu.freeze", [
        command("view-freeze-panes"),
        command("view-freeze-top-row"),
        command("view-freeze-first-column"),
        command("view-unfreeze"),
      ]),
      submenu("split", "menu.split", [
        command("split-horizontally"),
        command("split-vertically"),
        command("remove-split-panes"),
      ]),
      submenu("zoom", "menu.zoom", [
        command("zoom-in"),
        command("zoom-out"),
        command("zoom-reset"),
      ]),
    ],
  },
  {
    category: "insert",
    items: [
      submenu("cells", "menu.cells", [
        command("insert-cells"),
        command("insert-cells-shift-down"),
        command("insert-cells-shift-right"),
      ]),
      submenu("rows", "menu.rows", [
        command("insert-rows-above"),
        command("insert-rows-below"),
      ]),
      submenu("columns", "menu.columns", [
        command("insert-columns-left"),
        command("insert-columns-right"),
      ]),
      separator(),
      command("insert-hyperlink"),
      command("activate-hyperlink"),
      command("remove-hyperlink"),
      separator(),
      command("create-table"),
      command("insert-chart"),
      command("insert-pivot-table"),
      separator(),
      submenu("functions", "menu.functions", [
        command("formula-suggestion-sum"),
        command("formula-suggestion-average"),
        command("formula-suggestion-count"),
        command("formula-suggestion-min"),
        command("formula-suggestion-max"),
      ]),
    ],
  },
  {
    category: "format",
    items: [
      submenu("number", "menu.number", [
        command("format-number-automatic"),
        command("format-number-plain-text"),
        separator(),
        command("format-number-number"),
        command("format-number-percent"),
        command("format-number-scientific"),
        separator(),
        command("format-number-currency"),
        command("format-number-currency-rounded"),
        separator(),
        command("format-number-date"),
        command("format-number-time"),
        command("format-number-date-time"),
        command("format-number-duration"),
      ]),
      submenu("text", "menu.text", [
        command("format-bold"),
        command("format-italic"),
        command("format-underline"),
        command("format-strikethrough"),
      ]),
      submenu("font-size", "menu.fontSize", [
        command("format-font-size-8"),
        command("format-font-size-9"),
        command("format-font-size-10"),
        command("format-font-size-11"),
        command("format-font-size-12"),
        command("format-font-size-14"),
        command("format-font-size-16"),
        command("format-font-size-18"),
        command("format-font-size-20"),
        command("format-font-size-24"),
        command("format-font-size-28"),
        command("format-font-size-36"),
        command("format-font-size-48"),
        command("format-font-size-72"),
      ]),
      submenu("alignment", "toolbar.alignment", [
        command("align-left"),
        command("align-center"),
        command("align-right"),
        separator(),
        command("align-top"),
        command("align-middle"),
        command("align-bottom"),
      ]),
      submenu("wrapping", "toolbar.textWrapping.label", [
        command("wrap-overflow"),
        command("wrap-wrap"),
        command("wrap-clip"),
      ]),
      submenu("merge", "menu.mergeCells", [
        command("merge-all"),
        command("merge-horizontal"),
        command("merge-vertical"),
        command("split-cells"),
      ]),
      submenu("hide-unhide", "menu.hideUnhide", [
        command("hide-rows"),
        command("show-rows"),
        command("hide-columns"),
        command("show-columns"),
      ]),
      command("border-style-options"),
      command("text-style-options"),
      separator(),
      command("workbook-color-themes"),
      command("conditional-formatting"),
      command("clear-formatting"),
      separator(),
      submenu("protection", "menu.protection", [
        command("protect-sheet"),
        command("unprotect-sheet"),
        command("cell-locking"),
        command("lock-cells"),
        command("unlock-cells"),
      ]),
    ],
  },
  {
    category: "data",
    items: [
      command("create-filter"),
      command("clear-filter"),
      separator(),
      // "Table options" opens the table design inspector panel for the active cell's table (docs/ui-shell.md).
      submenu("table", "menu.table", [
        command("create-table"),
        command("table-options"),
      ]),
      submenu("group-outline", "menu.groupOutline", [
        command("group-rows"),
        command("ungroup-rows"),
        command("group-columns"),
        command("ungroup-columns"),
        separator(),
        command("outline-rows"),
        command("outline-columns"),
      ]),
      separator(),
      command("named-range-manager"),
      command("data-validation"),
      separator(),
      command("text-to-columns"),
      submenu("data-cleanup", "menu.dataCleanup", [
        command("remove-duplicates"),
        command("trim-whitespace"),
      ]),
      separator(),
      command("pivot-field-list"),
    ],
  },
] as const;

export const APP_MENU_CATEGORIES = APP_MENU_DEFINITIONS.map(({ category }) => category);
