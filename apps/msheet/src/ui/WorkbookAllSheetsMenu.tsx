import {isWhiteDocumentColor} from "./controls/color-picker-primitives";
import {useSyncExternalStore, type RefObject} from "react";
import {getWorkbookSheetTabsReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {CheckIcon} from "./icons";
import {MenuItem} from "./kit/Menu";
import {PopoverMenu} from "./kit/PopoverMenu";

/**
 * Scrollable app-chrome navigation, anchored above the all-sheets button; the session supplies visible sheet meaning.
 * Opening focuses the active sheet; Escape closes it and returns focus to the button.
 */
export function WorkbookAllSheetsMenu({session, displayLanguage, anchorRef, open, onClose, onSelect}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; anchorRef: RefObject<HTMLElement | null>; open: boolean;
  onClose: () => void; onSelect: (sheetId: string) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const model = getWorkbookSheetTabsReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  return <PopoverMenu open={open} anchorRef={anchorRef} onClose={onClose} side="top" label={t("sheet.allSheets")} size="body"
    popoverClassName="w-56 max-w-[90vw]" maxHeight={260}>
    {model.sheetTabs.map(sheet => <MenuItem role="menuitemradio" key={sheet.id} checked={sheet.id === model.activeSheetId}
      icon={sheet.id === model.activeSheetId ? <CheckIcon /> : null}
      // Selecting a sheet focuses its tab, not the button: the click is prevented so the menu does not refocus it.
      onClick={event => {event.preventDefault(); onSelect(sheet.id);}}>
      <span aria-hidden data-testid="all-sheets-tab-color-marker" data-color={sheet.color ?? ""}
        className={`h-2.5 w-2.5 shrink-0 rounded-full ${isWhiteDocumentColor(sheet.color) ? "border border-fg-muted shadow-sm" : "border border-fg/20"}`}
        style={{backgroundColor: sheet.color ?? "transparent"}} />
      <span className="min-w-0 truncate">{sheet.name}</span>
    </MenuItem>)}
  </PopoverMenu>;
}
