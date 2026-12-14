import {useLayoutEffect, useRef, useState} from "react";
import {Menu, MenuGroup, MenuItem, MenuSubmenu} from "./kit/Menu";
import {useOutsidePointerDown} from "./kit/Popover";
import {useMountedRef} from "./use-mounted-ref";
import {getWorkbookContextMenuPlacement} from "./spreadsheet-ui-renderer";
import type {WorkbookContextMenuReadModel, WorkbookContextMenuItem} from "./spreadsheet-ui-session";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {PasteSpecialIcon, RangeSelectIcon} from "./icons";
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
  // Submenus render inside the menu, so one containment check covers them.
  useOutsidePointerDown(target => Boolean(root.current?.contains(target)), () => close(false));
  const itemButton = (item: WorkbookContextMenuItem) => {
    const commandId = contextMenuCommandIds[item.id], shortcut = commandId ? getWorkbookShortcutLabel(commandId, platform) : undefined;
    // An item that opens a dialog ends with "…", as in the menu bar (`appMenuLabel`).
    const opensDialog = !!item.effect && item.effect.kind !== "openHyperlink";
    const label = t(item.clipboard ? `toolbar.${item.clipboard}` : labels[item.id.startsWith("table.") ? item.id.slice(6) : item.id] ?? item.id as UiMessageKey);
    return <MenuItem key={item.id} testId={`workbook-context-${item.id}`} disabled={busy || !item.enabled} icon={<WorkbookContextMenuIcon id={item.id} />} shortcut={shortcut}
      title={!item.enabled && item.disabledReason ? t(getWorkbookDisabledReasonKey("paste-special", item.disabledReason)) : undefined}
      onClick={() => {
        if (pending.current || !item.enabled) return; pending.current = true; setBusy(true); setError(undefined);
        void run(item).then(restoreFocus => {if (mounted.current) close(restoreFocus !== false);}).catch(failure => {if (mounted.current) setError(String(failure));})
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
      const nestedLabel = section.id === "pasteSpecial" ? t("toolbar.pasteSpecial") : section.id === "table" ? t("contextMenu.table")
        : section.id === "pivotSelection" ? t("contextMenu.selectPivotTableOptions") : undefined;
      const disabled = busy || !section.items.some(item => item.enabled);
      const reason = disabled ? section.items.find(item => item.disabledReason)?.disabledReason : undefined;
      const items = section.id === "clipboard" ? [...section.items].sort((a, b) => ["cut", "copy", "paste"].indexOf(a.id) - ["cut", "copy", "paste"].indexOf(b.id)) : section.items;
      return <MenuGroup key={section.id} label={nestedLabel} separated={index > 0}>
        {nestedLabel ? <MenuSubmenu label={nestedLabel} width={240} disabled={disabled} openOnHover
          title={reason ? t(getWorkbookDisabledReasonKey("paste-special", reason)) : undefined}
          triggerTestId={`workbook-context-${section.id}-trigger`} menuTestId={`workbook-context-${section.id}-menu`}
          icon={section.id === "pasteSpecial" ? <PasteSpecialIcon /> : <RangeSelectIcon />}>
          {items.map(itemButton)}
        </MenuSubmenu> : items.map(itemButton)}
      </MenuGroup>;
    })}
    {error ? <div role="alert" className="p-2 text-danger">{error}</div> : null}
  </Menu>;
}
