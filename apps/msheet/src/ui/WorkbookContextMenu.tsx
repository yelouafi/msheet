import {useEffect, useLayoutEffect, useRef, useState, type ReactNode} from "react";
import {Menu, MenuGroup, MenuItem, MenuSubmenu} from "./kit/Menu";
import {useOutsidePointerDown} from "./kit/Popover";
import {useMountedRef} from "./use-mounted-ref";
import {getWorkbookContextMenuPlacement} from "./spreadsheet-ui-renderer";
import type {WorkbookContextMenuReadModel, WorkbookContextMenuItem} from "./spreadsheet-ui-session";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ArrowsDownIcon, ClearAllIcon, FilterIcon, PasteSpecialIcon, RangeSelectIcon, SparklesIcon, TableMinusIcon, TablePlusIcon} from "./icons";
import {WorkbookContextMenuIcon} from "./workbook-context-menu-icons";
import {detectKeyboardPlatform, getWorkbookShortcutLabel} from "./workbook-shortcuts";
import {appMenuLabel} from "./app-menu-schema";
import {getWorkbookDisabledReasonKey} from "./workbook-command-finder-items";
const labels: Partial<Record<string, UiMessageKey>> = {
  "note.view":"note.view", "note.edit":"note.edit", "note.add":"note.add", "note.delete":"note.delete",
  "pasteSpecial.dialog": "pasteSpecial.moreOptions",
  "cellShift.insert.row": "cellShift.insertDown", "cellShift.insert.column": "cellShift.insertRight",
  "cellShift.delete.row": "cellShift.deleteUp", "cellShift.delete.column": "cellShift.deleteLeft",
  "insertCut.down": "contextMenu.insertCutCellsDown", "insertCut.right": "contextMenu.insertCutCellsRight",
  "insertCopied.down": "contextMenu.insertCopiedCellsDown", "insertCopied.right": "contextMenu.insertCopiedCellsRight",
  "hyperlink.edit": "hyperlink.editTitle",
  "pivot.select.report": "contextMenu.selectEntirePivotTable", "pivot.select.labels": "contextMenu.selectPivotTableLabels", "pivot.select.values": "contextMenu.selectPivotTableValues",
  "pivot.group": "contextMenu.groupPivotItems", "pivot.ungroup": "contextMenu.ungroupPivotItems",
  "pivot.showDetails": "contextMenu.showPivotDetails",
  trimWhitespace: "trimWhitespace.title", removeDuplicates: "toolbar.removeDuplicates.title", dataValidation: "dataValidation.title",
  "clear.content": "contextMenu.clearContent", "clear.formatting": "contextMenu.clearFormatting", "clear.all": "contextMenu.clearAll",
  "row.insertBefore": "contextMenu.insertRowsAbove", "row.insertAfter": "contextMenu.insertRowsBelow", "row.delete": "contextMenu.deleteRows", "row.hide": "contextMenu.hideRows", "row.show": "contextMenu.showHiddenRows", "row.group": "contextMenu.groupRows", "row.ungroup": "contextMenu.ungroupRows",
  "column.insertBefore": "contextMenu.insertColumnsLeft", "column.insertAfter": "contextMenu.insertColumnsRight", "column.delete": "contextMenu.deleteColumns", "column.hide": "contextMenu.hideColumns", "column.show": "contextMenu.showHiddenColumns", "column.group": "contextMenu.groupColumns", "column.ungroup": "contextMenu.ungroupColumns",
  filterByCellValue: "contextMenu.filterByCellValue",
  createFilter: "contextMenu.createFilter", clearFilter: "contextMenu.clearFilter", reapplyFilter: "contextMenu.reapplyFilter",
  "pasteSpecial.values": "toolbar.pasteSpecial.values", "pasteSpecial.formula": "toolbar.pasteSpecial.formulas", "pasteSpecial.formats": "toolbar.pasteSpecial.formats", "pasteSpecial.validation": "toolbar.pasteSpecial.validation", "pasteSpecial.column-width": "toolbar.pasteSpecial.columnWidths",
};
/** Sections that render as submenus in every menu kind. */
const submenus: Partial<Record<string, {label: UiMessageKey; icon: () => ReactNode}>> = {
  pasteSpecial: {label: "toolbar.pasteSpecial", icon: () => <PasteSpecialIcon />},
  table: {label: "contextMenu.table", icon: () => <RangeSelectIcon />},
  pivotSelection: {label: "contextMenu.selectPivotTableOptions", icon: () => <RangeSelectIcon />},
};
/** Cell-menu sections that render as submenus; row, column and select-all menus keep them flat, as in Excel.
 * Adjacent submenus of one `group` share a block without separators between them. */
const cellSubmenus: Partial<Record<string, {label: UiMessageKey; icon: () => ReactNode; group: "edit" | "data"}>> = {
  insert: {label: "contextMenu.insertSubmenu", icon: () => <TablePlusIcon />, group: "edit"},
  delete: {label: "contextMenu.deleteSubmenu", icon: () => <TableMinusIcon />, group: "edit"},
  clear: {label: "contextMenu.clearSubmenu", icon: () => <ClearAllIcon />, group: "edit"},
  filter: {label: "contextMenu.filterSubmenu", icon: () => <FilterIcon />, group: "data"},
  fill: {label: "contextMenu.fillSubmenu", icon: () => <ArrowsDownIcon />, group: "data"},
  dataTools: {label: "contextMenu.dataTools", icon: () => <SparklesIcon />, group: "data"},
};
/** The command whose disabled-reason messages explain a context item (`getWorkbookDisabledReasonKey`). */
const disabledReasonCommandIds: Partial<Record<string, string>> = {
  "pasteSpecial.values": "paste-special", "pasteSpecial.formula": "paste-special", "pasteSpecial.formats": "paste-special",
  "pasteSpecial.validation": "paste-special", "pasteSpecial.column-width": "paste-special", "pasteSpecial.dialog": "paste-special",
  createFilter: "create-filter", clearFilter: "clear-filter", reapplyFilter: "reapply-filter",
  "fill.down": "fill-down", "fill.up": "fill-up", "fill.left": "fill-left", "fill.right": "fill-right",
};
/** The message key for an item's disabled reason; an unmapped reason is a programming error, not a silent omission. */
function disabledReasonKey(item: WorkbookContextMenuItem): UiMessageKey | undefined {
  if (!item.disabledReason) return undefined;
  const commandId = disabledReasonCommandIds[item.id];
  if (!commandId) throw new Error(`Missing disabled-reason messages for context menu item ${item.id}`);
  return getWorkbookDisabledReasonKey(commandId, item.disabledReason);
}
/** A disabled submenu explains itself only when every item is disabled for the same stated reason. */
function submenuReasonKey(items: readonly WorkbookContextMenuItem[]): UiMessageKey | undefined {
  if (items.length === 0 || items.some(item => item.enabled)) return undefined;
  const keys = items.map(disabledReasonKey);
  return keys.every(key => key !== undefined && key === keys[0]) ? keys[0] : undefined;
}
/** Context menu items whose label shows a shortcut, by the command id the shortcut tables use. */
const contextMenuCommandIds: Partial<Record<string, string>> = {cut: "cut", copy: "copy", paste: "paste", "clear.content": "clear-content", "fill.down": "fill-down", "fill.right": "fill-right"};
export function WorkbookContextMenu({frame, anchor, model, displayLanguage, run, close}: {
  frame: Parameters<typeof getWorkbookContextMenuPlacement>[0]; anchor: {x: number; y: number}; model: WorkbookContextMenuReadModel;
  displayLanguage?: DisplayLanguageSetting; run(item: WorkbookContextMenuItem): Promise<boolean | void>; close(restoreFocus: boolean): void;
}) {
  const {t} = getUiStrings(displayLanguage), platform = detectKeyboardPlatform(), root = useRef<HTMLDivElement>(null), pending = useRef(false), mounted = useMountedRef();
  const [size, setSize] = useState<{width: number; height: number}>(), [error, setError] = useState<string>(), [busy, setBusy] = useState(false);
  useLayoutEffect(() => {const rect = root.current!.getBoundingClientRect(); setSize({width: rect.width, height: rect.height});
    root.current!.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({preventScroll: true});}, []);
  // A failed item keeps the menu open; focus returns to it once it is enabled again, so Escape still reaches the menu.
  const refocus = useRef<string | undefined>(undefined);
  useEffect(() => {
    if (busy || !refocus.current) return;
    const id = refocus.current; refocus.current = undefined;
    root.current?.querySelector<HTMLButtonElement>(`[data-testid="workbook-context-${id}"]`)?.focus({preventScroll: true});
  }, [busy]);
  // Submenus render inside the menu, so one containment check covers them.
  useOutsidePointerDown(target => Boolean(root.current?.contains(target)), () => close(false));
  const itemButton = (item: WorkbookContextMenuItem) => {
    const commandId = contextMenuCommandIds[item.id], shortcut = commandId ? getWorkbookShortcutLabel(commandId, platform) : undefined;
    // An item that opens a dialog ends with "…", as in the menu bar (`appMenuLabel`).
    const opensDialog = !!item.effect && item.effect.kind !== "openHyperlink";
    const reasonKey = disabledReasonKey(item);
    const label = t(item.clipboard ? `toolbar.${item.clipboard}` : labels[item.id.startsWith("table.") ? item.id.slice(6) : item.id] ?? item.id as UiMessageKey);
    return <MenuItem key={item.id} testId={`workbook-context-${item.id}`} disabled={busy || !item.enabled} icon={<WorkbookContextMenuIcon id={item.id} />} shortcut={shortcut}
      title={!item.enabled && reasonKey ? t(reasonKey) : undefined}
      onClick={() => {
        if (pending.current || !item.enabled) return; pending.current = true; setBusy(true); setError(undefined);
        void run(item).then(restoreFocus => {if (mounted.current) close(restoreFocus !== false);})
          .catch(failure => {if (mounted.current) {setError(String(failure)); refocus.current = item.id;}})
          .finally(() => {pending.current = false; if (mounted.current) setBusy(false);});
      }}>
      <span className="min-w-0 flex-1">{appMenuLabel(label, opensDialog)}</span>
      {item.unavailableReason ? <span className="max-w-40 whitespace-normal text-caption">{t(item.unavailableReason === "threaded" ? "note.threaded" : item.unavailableReason === "protected" ? "note.protected" : "note.unavailable")}</span> : null}
    </MenuItem>;
  };
  return <Menu ref={root} label={t(`contextMenu.${model.kind === "all" ? "cell" : model.kind}Actions`)} testId="workbook-context-menu" size="body"
    className="absolute z-(--layer-popover) overflow-auto" style={getWorkbookContextMenuPlacement(frame, anchor, size)} onPointerDown={event => {
      event.stopPropagation();
      (event.target as Element).closest<HTMLButtonElement>('button:not(:disabled)')?.focus({preventScroll: true});
    }} onMouseDown={event => event.preventDefault()} onContextMenu={event => event.preventDefault()}
    onKeyDown={event => {
      if (event.defaultPrevented) return;
      if (event.key === "Escape" || event.key === "Tab") {event.preventDefault(); event.stopPropagation(); close(true);}
    }}>
    {model.sections.map((section, index) => {
      const cellSubmenu = model.kind === "cell" ? cellSubmenus[section.id] : undefined, submenu = submenus[section.id] ?? cellSubmenu;
      const previous = index > 0 && model.kind === "cell" ? cellSubmenus[model.sections[index - 1].id] : undefined;
      const nestedLabel = submenu ? t(submenu.label) : undefined;
      // Busy disables the items, not the submenu: closing it would unmount the focused item and strand keyboard focus.
      const disabled = !section.items.some(item => item.enabled);
      const reason = disabled ? submenuReasonKey(section.items) : undefined;
      return <MenuGroup key={section.id} label={nestedLabel} separated={index > 0 && !(cellSubmenu && previous?.group === cellSubmenu.group)}>
        {submenu && nestedLabel ? <MenuSubmenu label={nestedLabel} width={240} disabled={disabled} openOnHover
          title={reason ? t(reason) : undefined}
          triggerTestId={`workbook-context-${section.id}-trigger`} menuTestId={`workbook-context-${section.id}-menu`}
          icon={submenu.icon()}>
          {section.items.map(itemButton)}
        </MenuSubmenu> : section.items.map(itemButton)}
      </MenuGroup>;
    })}
    {error ? <div role="alert" className="p-2 text-danger">{error}</div> : null}
  </Menu>;
}
