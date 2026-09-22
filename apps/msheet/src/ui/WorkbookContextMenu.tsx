import {handleMenuKeyboardNavigation} from "./menu-primitives";
import {useMountedRef} from "./use-mounted-ref";
import {useEffect, useLayoutEffect, useRef, useState} from "react";
import {getWorkbookContextMenuPlacement} from "./spreadsheet-ui-renderer";
import type {WorkbookContextMenuReadModel, WorkbookContextMenuItem} from "./spreadsheet-ui-session";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
const labels: Partial<Record<string, UiMessageKey>> = {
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
  const [size, setSize] = useState<{width: number; height: number}>(), [error, setError] = useState<string>(), [busy, setBusy] = useState(false);
  useLayoutEffect(() => {const rect = root.current!.getBoundingClientRect(); setSize({width: rect.width, height: rect.height});
    root.current!.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({preventScroll: true});}, []);
  useEffect(() => {
    const dismiss = (event: PointerEvent) => {if (!root.current?.contains(event.target as Node)) close(false);};
    document.addEventListener("pointerdown", dismiss, true);
    return () => {document.removeEventListener("pointerdown", dismiss, true);};
  }, [close]);
  return <div ref={root} role="menu" aria-label={t(`contextMenu.${model.kind === "all" ? "cell" : model.kind}Actions`)} data-testid="workbook-context-menu" className="absolute z-50 overflow-auto rounded border border-gray-300 bg-white p-1 text-sm shadow-lg"
    style={getWorkbookContextMenuPlacement(frame, anchor, size)} onPointerDown={event => event.stopPropagation()} onContextMenu={event => event.preventDefault()}
    onKeyDown={event => {
      if (event.key === "Escape" || event.key === "Tab") {event.preventDefault(); event.stopPropagation(); close(true); return;}
      handleMenuKeyboardNavigation(event);
      if (event.defaultPrevented) event.stopPropagation();
    }}>
    {model.sections.map((section, index) => <div key={section.id} role="group" aria-label={section.id === "table" ? t("contextMenu.table") : section.id === "pasteSpecial" ? t("toolbar.pasteSpecial") : section.id === "pivotSelection" ? t("contextMenu.selectPivotTableOptions") : undefined} className={index ? "mt-1 border-t border-gray-200 pt-1" : undefined}>
      {section.id === "table" ? <div className="px-2 py-1 font-semibold">{t("contextMenu.table")}</div> : null}
      {section.items.map(item => <button key={item.id} type="button" role="menuitem" data-testid={`workbook-context-${item.id}`} disabled={busy || !item.enabled}
        className="block w-full rounded px-2 py-1 text-left hover:bg-gray-100 focus:bg-blue-50 disabled:text-gray-400"
        onClick={() => {
          if (pending.current || !item.enabled) return; pending.current = true; setBusy(true); setError(undefined);
          void run(item).then(restoreFocus => {if (mounted.current) close(restoreFocus !== false);}).catch(failure => {if (mounted.current) setError(String(failure));})
            .finally(() => {pending.current = false; if (mounted.current) setBusy(false);});
        }}>{t(item.clipboard ? `toolbar.${item.clipboard}` : labels[item.id.startsWith("table.") ? item.id.slice(6) : item.id] ?? item.id as UiMessageKey)}</button>)}
    </div>)}
    {error ? <div role="alert" className="p-2 text-red-700">{error}</div> : null}
  </div>;
}
