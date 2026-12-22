import type { UiMessageKey } from "./ui-messages";
type SpreadsheetCommandCategory = "file" | "edit" | "view" | "insert" | "format" | "data" | "tools";

export type AppMenuNode =
  | {
      kind: "command";
      commandId: string;
      labelKey?: UiMessageKey;
      /**
       * The command needs more input before anything happens (a dialog, the browser's file picker, the Find card, print
       * preview, a panel that creates nothing until edited): its label, and only then, ends with "…" (docs/ui-shell.md,
       * "Toolbar"). Popovers whose items apply on click and commands that act at once get none.
       */
      opensSurface?: true;
    }
  | {
      kind: "separator";
    }
  | {
      kind: "submenu";
      id: string;
      labelKey: UiMessageKey;
      items: readonly AppMenuNode[];
      /**
       * Items the host provides each time the submenu opens (an `AppMenuItemSource` by this id), listed before `items`
       * and a separator. Without that source the submenu is left out.
       */
      source?: string;
    };

export interface AppMenuDefinition {
  category: Exclude<SpreadsheetCommandCategory, "tools">;
  items: readonly AppMenuNode[];
}

/** A menu label ends with "…" exactly when its command opens a surface (`opensSurface`); menus and context menus. */
export function appMenuLabel(label: string, opensSurface: boolean): string {
  const bare = label.replace(/\s*(…|\.\.\.)$/, "");
  return opensSurface ? `${bare}…` : bare;
}

const command = (commandId: string, labelKey?: UiMessageKey): AppMenuNode => ({
  kind: "command",
  commandId,
  ...(labelKey ? { labelKey } : {}),
});

/** A command that opens a surface (`opensSurface`). */
const surface = (commandId: string, labelKey?: UiMessageKey): AppMenuNode => ({
  kind: "command",
  commandId,
  ...(labelKey ? { labelKey } : {}),
  opensSurface: true,
});

const separator = (): AppMenuNode => ({ kind: "separator" });

const submenu = (
  id: string,
  labelKey: UiMessageKey,
  items: readonly AppMenuNode[],
): AppMenuNode => ({ kind: "submenu", id, labelKey, items });

/** A submenu listing the host's `source` items when it opens, then `items`. */
const sourcedSubmenu = (
  id: string,
  labelKey: UiMessageKey,
  source: string,
  items: readonly AppMenuNode[],
): AppMenuNode => ({ kind: "submenu", id, labelKey, items, source });

export const APP_MENU_DEFINITIONS: readonly AppMenuDefinition[] = [
  {
    category: "file",
    items: [
      command("file-new-workbook"),
      surface("file-open-workbook"),
      // The most recently saved other workbooks in this browser (Workbooks… lists them all).
      sourcedSubmenu("open-recent", "menu.openRecent", "recent-workbooks", []),
      surface("file-workbooks"),
      separator(),
      command("file-save"),
      // Save as… downloads under a chosen name and format (it replaced Save a copy and the Download submenu, which stay
      // in the command finder); Make a copy duplicates the workbook in this browser.
      surface("file-save-as"),
      command("file-make-copy"),
      surface("file-version-history"),
      separator(),
      surface("file-import-delimited"),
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
      surface("print"),
      separator(),
      surface("settings"),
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
        surface("paste-special", "menu.morePasteOptions"),
      ]),
      command("duplicate-object"),
      separator(),
      submenu("clear", "menu.clear", [
        command("clear-content"),
        command("clear-formatting"),
        command("clear-all"),
      ]),
      submenu("delete", "menu.delete", [
        surface("delete-cells"),
        command("delete-cells-shift-up"),
        command("delete-cells-shift-left"),
        separator(),
        command("delete-rows"),
        command("delete-columns"),
      ]),
      separator(),
      submenu("find-select", "menu.findAndSelect", [
        surface("find"),
        surface("replace"),
        surface("go-to"),
      ]),
      submenu("fill", "menu.fill", [
        command("fill-down"),
        command("fill-right"),
        command("fill-up"),
        command("fill-left"),
        separator(),
        surface("fill-series"),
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
        command("view-menus"),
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
        surface("insert-cells"),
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
      // The link trio: insert or edit, follow, remove.
      surface("insert-hyperlink"),
      command("activate-hyperlink"),
      command("remove-hyperlink"),
      separator(),
      surface("create-table", "menu.table"),
      command("insert-chart", "menu.chart"),
      separator(),
      surface("insert-pivot-table", "menu.pivotTable"),
      surface("pivot-field-list"),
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
      separator(),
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
      separator(),
      command("border-style-options"),
      command("text-style-options"),
      separator(),
      surface("workbook-color-themes"),
      surface("conditional-formatting"),
      command("clear-formatting"),
      separator(),
      submenu("hide-unhide", "menu.hideUnhide", [
        command("hide-rows"),
        command("show-rows"),
        command("hide-columns"),
        command("show-columns"),
      ]),
      submenu("protection", "menu.protection", [
        surface("protect-sheet"),
        surface("unprotect-sheet"),
        surface("cell-locking"),
        separator(),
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
      command("reapply-filter"),
      separator(),
      // "Table options" opens the table design inspector panel for the active cell's table (docs/ui-shell.md).
      submenu("table", "menu.table", [
        surface("create-table"),
        surface("table-options"),
      ]),
      separator(),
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
      surface("named-range-manager"),
      surface("data-validation"),
      separator(),
      surface("text-to-columns"),
      submenu("data-cleanup", "menu.dataCleanup", [
        surface("remove-duplicates"),
        command("trim-whitespace"),
      ]),
    ],
  },
] as const;

export const APP_MENU_CATEGORIES = APP_MENU_DEFINITIONS.map(({ category }) => category);

/** Command ids the menus mark `opensSurface`; the command finder labels them the same way. */
export const APP_MENU_SURFACE_COMMANDS: ReadonlySet<string> = new Set((function collect(nodes: readonly AppMenuNode[]): string[] {
  return nodes.flatMap(node => node.kind === "command" ? (node.opensSurface ? [node.commandId] : []) : node.kind === "submenu" ? collect(node.items) : []);
})(APP_MENU_DEFINITIONS.flatMap(definition => definition.items)));
