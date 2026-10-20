import {handleMenuKeyboardNavigation, MENU_SURFACE_CLASS, getMenuItemClass, MenuShortcut} from "./menu-primitives";
import {useMountedRef} from "./use-mounted-ref";
import {useEffect, useId, useLayoutEffect, useRef, useState} from "react";
import {getWorkbookContextMenuPlacement} from "./spreadsheet-ui-renderer";
import type {WorkbookContextMenuReadModel, WorkbookContextMenuItem} from "./spreadsheet-ui-session";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {MenuSubmenu} from "./MenuSubmenu";
import {ChevronRightIcon, PasteSpecialIcon, RangeSelectIcon} from "./icons";
import {WorkbookContextMenuIcon} from "./workbook-context-menu-icons";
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
  trimWhitespace: "trimWhitespace.title", removeDuplicates: "toolbar.removeDuplicates.title",
  "clear.content": "contextMenu.clearContent", "clear.formatting": "contextMenu.clearFormatting", "clear.all": "contextMenu.clearAll",
  "row.insertBefore": "contextMenu.insertRowsAbove", "row.insertAfter": "contextMenu.insertRowsBelow", "row.delete": "contextMenu.deleteRows", "row.hide": "contextMenu.hideRows", "row.show": "contextMenu.showHiddenRows", "row.group": "contextMenu.groupRows", "row.ungroup": "contextMenu.ungroupRows",
  "column.insertBefore": "contextMenu.insertColumnsLeft", "column.insertAfter": "contextMenu.insertColumnsRight", "column.delete": "contextMenu.deleteColumns", "column.hide": "contextMenu.hideColumns", "column.show": "contextMenu.showHiddenColumns", "column.group": "contextMenu.groupColumns", "column.ungroup": "contextMenu.ungroupColumns",
  filterByCellValue: "contextMenu.filterByCellValue",
  createFilter: "contextMenu.createFilter", clearFilter: "contextMenu.clearFilter",
  "pasteSpecial.values": "toolbar.pasteSpecial.values", "pasteSpecial.formula": "toolbar.pasteSpecial.formulas", "pasteSpecial.formats": "toolbar.pasteSpecial.formats", "pasteSpecial.validation": "toolbar.pasteSpecial.validation", "pasteSpecial.column-width": "toolbar.pasteSpecial.columnWidths",
};
export function WorkbookContextMenu({frame, anchor, model, displayLanguage, run, close}: {
  frame: Parameters<typeof getWorkbookContextMenuPlacement>[0]; anchor: {x: number; y: number}; model: WorkbookContextMenuReadModel;
  displayLanguage?: DisplayLanguageSetting; run(item: WorkbookContextMenuItem): Promise<boolean | void>; close(restoreFocus: boolean): void;
}) {
  const {t} = getUiStrings(displayLanguage), root = useRef<HTMLDivElement>(null), pending = useRef(false), mounted = useMountedRef();
  const ownerId = useId(), [submenu, setSubmenu] = useState<string>();
  const [size, setSize] = useState<{width: number; height: number}>(), [error, setError] = useState<string>(), [busy, setBusy] = useState(false);
  useLayoutEffect(() => {const rect = root.current!.getBoundingClientRect(); setSize({width: rect.width, height: rect.height});
    root.current!.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({preventScroll: true});}, []);
  useEffect(() => {
    const dismiss = (event: PointerEvent) => {
      const target = event.target;
      if (target instanceof Element && (root.current?.contains(target) || target.closest("[data-menu-owned-by]")?.getAttribute("data-menu-owned-by") === ownerId)) return;
      close(false);
    };
    document.addEventListener("pointerdown", dismiss, true);
    return () => {document.removeEventListener("pointerdown", dismiss, true);};
  }, [close, ownerId]);
  const itemButton = (item: WorkbookContextMenuItem, nested = false) => {
    const disabled = busy || !item.enabled;
    const shortcut = ({cut: "Ctrl+X", copy: "Ctrl+C", paste: "Ctrl+V", "clear.content": "Delete", "fill.down": "Ctrl+D", "fill.right": "Ctrl+R"} as Record<string, string>)[item.id];
    return <button key={item.id} type="button" role="menuitem" data-testid={`workbook-context-${item.id}`} disabled={disabled}
      className={`${getMenuItemClass({disabled})} whitespace-nowrap text-[13px]`}
      onMouseEnter={() => {if (!nested) setSubmenu(undefined);}}
      onFocus={() => {if (!nested) setSubmenu(undefined);}}
      onClick={() => {
        if (pending.current || !item.enabled) return; pending.current = true; setBusy(true); setError(undefined);
        void run(item).then(restoreFocus => {if (mounted.current) close(restoreFocus !== false);}).catch(failure => {if (mounted.current) setError(String(failure));})
          .finally(() => {pending.current = false; if (mounted.current) setBusy(false);});
      }}>
      <span aria-hidden="true" className={`flex h-5 w-5 shrink-0 items-center justify-center ${disabled ? "text-gray-300" : "text-gray-500"}`}><WorkbookContextMenuIcon id={item.id} /></span>
      <span className="min-w-0 flex-1">{t(item.clipboard ? `toolbar.${item.clipboard}` : labels[item.id.startsWith("table.") ? item.id.slice(6) : item.id] ?? item.id as UiMessageKey)}</span>
      {item.unavailableReason ? <span className="max-w-40 whitespace-normal text-xs">{t(item.unavailableReason === "threaded" ? "note.threaded" : item.unavailableReason === "protected" ? "note.protected" : "note.unavailable")}</span> : null}
      {shortcut ? <span aria-hidden="true"><MenuShortcut>{shortcut}</MenuShortcut></span> : null}
    </button>;
  };
  return <div ref={root} role="menu" aria-label={t(`contextMenu.${model.kind === "all" ? "cell" : model.kind}Actions`)} data-testid="workbook-context-menu"
    data-menu-owned-by={ownerId} className={`absolute z-50 overflow-auto ${MENU_SURFACE_CLASS}`}
    style={getWorkbookContextMenuPlacement(frame, anchor, size)} onPointerDown={event => {
      event.stopPropagation();
      (event.target as Element).closest<HTMLButtonElement>('button:not(:disabled)')?.focus({preventScroll: true});
    }} onMouseDown={event => event.preventDefault()} onContextMenu={event => event.preventDefault()}
    onKeyDown={event => {
      if (event.defaultPrevented) return;
      if (event.key === "Escape" || event.key === "Tab") {event.preventDefault(); event.stopPropagation(); close(true); return;}
      handleMenuKeyboardNavigation(event);
      if (event.defaultPrevented) event.stopPropagation();
    }}>
    {model.sections.map((section, index) => {
      const nestedLabel = section.id === "pasteSpecial" ? t("toolbar.pasteSpecial") : section.id === "table" ? t("contextMenu.table")
        : section.id === "pivotSelection" ? t("contextMenu.selectPivotTableOptions") : undefined;
      const disabled = busy || !section.items.some(item => item.enabled);
      const items = section.id === "clipboard" ? [...section.items].sort((a, b) => ["cut", "copy", "paste"].indexOf(a.id) - ["cut", "copy", "paste"].indexOf(b.id)) : section.items;
      return <div key={section.id} role="group" aria-label={nestedLabel} className={index ? "mt-1 border-t border-gray-100 pt-1" : undefined}>
        {nestedLabel ? <MenuSubmenu ownerId={ownerId} menuLabel={nestedLabel} triggerRole="menuitem" width={240} disabled={disabled} openOnHover
          open={submenu === section.id} onOpenChange={open => setSubmenu(open ? section.id : undefined)}
          triggerTestId={`workbook-context-${section.id}-trigger`} menuTestId={`workbook-context-${section.id}-menu`}
          triggerClassName={`${getMenuItemClass({disabled})} text-[13px]`} menuClassName={`fixed z-[80] max-h-[calc(100vh-16px)] overflow-auto ${MENU_SURFACE_CLASS}`}
          triggerContent={<><span aria-hidden="true" className="flex h-5 w-5 shrink-0 items-center justify-center text-gray-500">{section.id === "pasteSpecial" ? <PasteSpecialIcon /> : <RangeSelectIcon />}</span><span className="flex-1 text-left">{nestedLabel}</span><ChevronRightIcon /></>}>
          {items.map(item => itemButton(item, true))}
        </MenuSubmenu> : items.map(item => itemButton(item))}
      </div>;
    })}
    {error ? <div role="alert" className="p-2 text-red-700">{error}</div> : null}
  </div>;
}
