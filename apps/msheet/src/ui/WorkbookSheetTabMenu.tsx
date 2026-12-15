import {useMountedRef} from "./use-mounted-ref";
import {useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore} from "react";
import {createPortal} from "react-dom";
import {getWorkbookSheetManagementReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {Menu, MenuItem} from "./kit/Menu";
import {useOutsidePointerDown} from "./kit/Popover";
import {placeAnchored} from "./kit/placement";
import {WorkbookMoveCopySheetDialog} from "./WorkbookMoveCopySheetDialog";
import {WorkbookDeleteSheetDialog} from "./WorkbookDeleteSheetDialog";
import {SheetTabColorDialogView} from "./SheetTabColorDialogView";
import {UnhideSheetDialogView} from "./UnhideSheetDialogView";

export type WorkbookSheetDialogKind = "moveCopy" | "delete" | "tabColor" | "unhide";

export function WorkbookSheetTabMenu({session, target, displayLanguage, onClose, onRename, onOpenDialog, onOutcome, onError}: {
  session: WorkbookSession; target: {sheetId: string; x: number; y: number}; displayLanguage?: DisplayLanguageSetting;
  onClose: (restoreFocus: boolean) => void; onRename: () => void;
  /** Opens a sheet dialog for the target in the modal slot; the menu closes. */
  onOpenDialog: (kind: WorkbookSheetDialogKind, target: {sheetId: string; name: string}) => void;
  onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const model = getWorkbookSheetManagementReadModel(snapshot, target.sheetId), {t} = getUiStrings(displayLanguage);
  const [pending, setPending] = useState(false), [error, setError] = useState<string>();
  const [position, setPosition] = useState<{left: number; top: number; maxHeight?: number}>({left: target.x, top: target.y});
  const root = useRef<HTMLDivElement>(null), busy = useRef(false), active = useMountedRef();
  const closeRef = useRef(onClose); closeRef.current = onClose;
  useLayoutEffect(() => {
    if (!root.current) return;
    // Anchored at the pointer (or the tab's corner): below it, or above when the bottom bar leaves no room.
    const point = {left: target.x, top: target.y, right: target.x, bottom: target.y};
    const {left, top, maxHeight} = placeAnchored({anchor: point, size: {width: root.current.offsetWidth, height: root.current.scrollHeight},
      viewport: {width: innerWidth, height: innerHeight}, gap: 0, padding: 4});
    setPosition({left, top, maxHeight});
    root.current.querySelector<HTMLButtonElement>('button:not([disabled])')?.focus();
  }, [target.x, target.y]);
  // The sheet actions button toggles the menu itself, so pressing it is not an outside press.
  useOutsidePointerDown(element => Boolean(root.current?.contains(element) || element.closest('[data-testid="workbook-sheet-actions"]')), () => closeRef.current(false));
  useEffect(() => {
    const resize = () => closeRef.current(false);
    window.addEventListener("resize", resize);
    return () => window.removeEventListener("resize", resize);
  }, []);
  const submit = async (command: Parameters<WorkbookSession["execute"]>[0]) => {
    if (busy.current) return false;
    busy.current = true; setPending(true); setError(undefined);
    try {
      const result = await session.execute(command);
      onOutcome(result);
      if (!active.current) return false;
      if (result.status === "rejected") {setError(result.message); return false;}
      if (result.status !== "committed" && result.status !== "unchanged") return false;
      onClose(true);
      return true;
    } catch (failure) {if (active.current) {setError(String(failure)); onError(failure);} return false;}
    finally {busy.current = false; if (active.current) setPending(false);}
  };
  if (!model) return null;
  const dialog = (kind: WorkbookSheetDialogKind) => onOpenDialog(kind, {sheetId: model.sheetId, name: model.name});
  const item = (label: UiMessageKey, handler: () => void, disabled = !model.enabled, destructive = false) =>
    <MenuItem disabled={pending || disabled} destructive={destructive} onClick={handler}>{t(label)}</MenuItem>;
  return createPortal(<Menu ref={root} label={t("sheet.actions")} size="body" className="fixed z-(--layer-popover) w-56 max-w-[95vw] overflow-auto" style={position}
      onKeyDown={event => {
        if (event.key === "Escape") {event.preventDefault(); onClose(true);}
        else if (event.key === "Tab") onClose(false);
        // Keys the menu does not handle stay in it as well (the sheet tabs and the grid must not act on them).
        event.stopPropagation();
      }}>
      {item("sheet.moveOrCopy", () => dialog("moveCopy"))}
      {item("sheet.duplicate", () => {void submit(model.duplicateCommand);})}
      {item("sheet.moveLeft", () => {if (model.moveLeftCommand) void submit(model.moveLeftCommand);}, !model.moveLeftCommand)}
      {item("sheet.moveRight", () => {if (model.moveRightCommand) void submit(model.moveRightCommand);}, !model.moveRightCommand)}
      <MenuItem disabled={pending || !model.enabled} shortcut="F2" onClick={onRename}>{t("sheet.rename")}</MenuItem>
      {item("sheet.tabColor", () => dialog("tabColor"))}
      {item("sheet.unhideMenu", () => dialog("unhide"), !model.enabled || model.hiddenSheets.length === 0)}
      {item("sheet.hide", () => {if (model.hideCommand) void submit(model.hideCommand);}, !model.hideCommand)}
      {item("sheet.delete", () => dialog("delete"), !model.deleteCommand, true)}
      {error ? <p role="alert" className="px-2 text-caption text-danger">{error}</p> : null}
    </Menu>, document.body);
}

/** The sheet dialogs opened from the tab menu, for the target captured when they opened. */
export function WorkbookSheetDialog({session, kind, target, displayLanguage, onClose, onReturnFocus, onOutcome, onError}: {
  session: WorkbookSession; kind: WorkbookSheetDialogKind; target: {sheetId: string; name: string}; displayLanguage?: DisplayLanguageSetting;
  onClose: () => void; onReturnFocus: () => void; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const model = getWorkbookSheetManagementReadModel(snapshot, target.sheetId), active = useMountedRef();
  const submit = async (command: Parameters<WorkbookSession["execute"]>[0]) => {
    try {
      const result = await session.execute(command);
      onOutcome(result);
      return active.current && (result.status === "committed" || result.status === "unchanged");
    } catch (failure) {if (active.current) onError(failure); return false;}
  };
  if (!model) return null;
  const props = {displayLanguage, onClose, onReturnFocus};
  return createPortal(kind === "moveCopy" ? <WorkbookMoveCopySheetDialog session={session} sheetId={model.sheetId} {...props} onOutcome={onOutcome} onError={onError} />
    : kind === "delete" ? <WorkbookDeleteSheetDialog session={session} target={target} {...props} onOutcome={onOutcome} onError={onError} />
    : kind === "tabColor" ? <SheetTabColorDialogView model={{sheetName: model.name, color: model.color || undefined}} {...props}
      onSubmit={color => submit({...model.colorCommand, color: color ?? null})} />
    : <UnhideSheetDialogView hiddenSheets={model.hiddenSheets} {...props}
      onSubmit={sheetId => {const sheet = model.hiddenSheets.find(sheet => sheet.id === sheetId); return sheet ? submit(sheet.command) : false;}} />, document.body);
}
