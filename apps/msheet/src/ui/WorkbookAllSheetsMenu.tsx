import {useEffect, useLayoutEffect, useRef, useSyncExternalStore} from "react";
import {getWorkbookSheetTabsReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {getMenuItemClass, handleMenuKeyboardNavigation, MENU_SURFACE_CLASS} from "./menu-primitives";

/** Scrollable app-chrome navigation; the session supplies visible sheet meaning. */
export function WorkbookAllSheetsMenu({session, displayLanguage, onClose, onSelect}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting;
  onClose: (restoreFocus: boolean) => void; onSelect: (sheetId: string) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const model = getWorkbookSheetTabsReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const root = useRef<HTMLDivElement>(null), close = useRef(onClose); close.current = onClose;
  useLayoutEffect(() => {root.current?.querySelector<HTMLButtonElement>('[aria-checked="true"]')?.focus();}, []);
  useEffect(() => {
    const dismiss = (event: PointerEvent) => {
      if (event.target instanceof Element && event.target.closest('[data-testid="workbook-all-sheets"]')) return;
      if (event.target instanceof Node && !root.current?.contains(event.target)) close.current(false);
    };
    document.addEventListener("pointerdown", dismiss, true);
    return () => document.removeEventListener("pointerdown", dismiss, true);
  }, []);
  return <div ref={root} role="menu" aria-label={t("sheet.allSheets")} className={`absolute bottom-full left-0 z-[110] mb-1 max-h-[min(260px,70vh)] w-56 max-w-[90vw] overflow-y-auto ${MENU_SURFACE_CLASS}`}
    onKeyDown={event => {
      if (event.key === "Escape") {event.preventDefault(); onClose(true);}
      else if (event.key === "Tab") onClose(false);
      else handleMenuKeyboardNavigation(event);
      event.stopPropagation();
    }}>
    {model.sheetTabs.map(sheet => <button type="button" role="menuitemradio" key={sheet.id} aria-checked={sheet.id === model.activeSheetId}
      className={getMenuItemClass()} onClick={() => onSelect(sheet.id)}>
      <span aria-hidden className="w-3 shrink-0 text-green-700">{sheet.id === model.activeSheetId ? "✓" : ""}</span>
      <span aria-hidden data-testid="all-sheets-tab-color-marker" data-color={sheet.color ?? ""}
        className={`h-2.5 w-2.5 shrink-0 rounded-full ${sheet.color?.toLowerCase() === "#ffffff" ? "border border-gray-500 shadow-sm" : "border border-black/20"}`}
        style={{backgroundColor: sheet.color ?? "transparent"}} />
      <span className="min-w-0 truncate">{sheet.name}</span>
    </button>)}
  </div>;
}
