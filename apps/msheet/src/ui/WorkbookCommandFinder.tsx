import {AppMenuBarContent, type AppMenuCommand, type AppMenuItemSource} from "./AppMenuBarContent";
import {APP_MENU_SURFACE_COMMANDS, appMenuLabel} from "./app-menu-schema";
import {getUiStrings} from "./ui-messages";
import {useMemo, useEffect, useRef, useState, useSyncExternalStore, type ReactNode} from "react";
import {getWorkbookCommandCatalogReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionController, WorkbookInteractionResult} from "@msheet/interaction";
import {CommandFinder, type CommandFinderItem} from "./CommandFinder";
import {getWorkbookCommandFinderItems} from "./workbook-command-finder-items";
import {detectKeyboardPlatform, getWorkbookShortcutLabel} from "./workbook-shortcuts";
import {WorkbookMergeConfirmation} from "./WorkbookMergeControls";
import {useSurfaceModalHost} from "./surface-modal-host";
import {runWorkbookContextClipboard} from "./workbook-context-clipboard";
import {openSafeHyperlinkUrl} from "./hyperlink-browser";
import type {DisplayLanguageSetting} from "./display-language";

export interface WorkbookFinderHostCommand extends CommandFinderItem {
  /** App-owned dialogs, renderer controls and browser effects only. */
  readonly checked?: boolean;
  readonly radioGroup?: string;
  readonly run: () => void | Promise<void>;
}

/**
 * Remain mounted while closed so merge confirmation and async dispatch retain their lifetime. The menu bar runs the
 * same commands; `renderMenuBar` places it (the workspace's title and menu row) and may leave it out (Hide menus),
 * which unmounts only that subtree.
 */
export function WorkbookCommandFinder({session, controller, open, onClose, hostCommands, menuSources, displayLanguage, onOutcome, onError, returnFocusToSheet, renderMenuBar, onEditColorTheme}: {
  renderMenuBar?: (menuBar: ReactNode) => ReactNode; onEditColorTheme?: () => void;
  /** Items the menu bar's sourced submenus load when they open (File > Open recent). */
  menuSources?: ReadonlyMap<string, AppMenuItemSource>;
  session: WorkbookSession; controller: WorkbookInteractionController; open: boolean; onClose: () => void;
  hostCommands: readonly WorkbookFinderHostCommand[]; displayLanguage?: DisplayLanguageSetting;
  onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void; returnFocusToSheet: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const [menuOpen, setMenuOpen] = useState(false);
  const {t} = getUiStrings(displayLanguage), platform = detectKeyboardPlatform();
  const catalog = useMemo(() => open || menuOpen ? getWorkbookCommandCatalogReadModel(snapshot) : null, [open, menuOpen, snapshot]);
  const host = useSurfaceModalHost(), latestHost = useRef(host); latestHost.current = host;
  const confirmation = host.modal?.id === "mergeConfirmation" && host.modal.args.origin === "finder" ? host.modal.args.command : null;
  const lifetime = useRef(0), pending = useRef(false);
  const latestHostCommands = useRef(hostCommands); latestHostCommands.current = hostCommands;
  useEffect(() => {
    lifetime.current++; pending.current = false;
    const {modal, close} = latestHost.current;
    if (modal?.id === "mergeConfirmation" && modal.args.origin === "finder") close("mergeConfirmation");
    return () => {lifetime.current++;};
  }, [session]);
  useEffect(() => {
    if (catalog && catalog.preparation.cellShifts.canCheck && catalog.preparation.cellShifts.status === "unchecked") {
      const epoch = lifetime.current;
      void session.requestCellShiftAvailability().catch(error => {if (epoch === lifetime.current) onError(error);});
    }
  }, [open, session, snapshot, catalog?.preparation.cellShifts.canCheck, catalog?.preparation.cellShifts.status, onError]);
  const execute = async (id: string) => {
    if (pending.current) return;
    const current = session.snapshot(), item = getWorkbookCommandCatalogReadModel(current).items.find(item => item.id === id);
    const epoch = lifetime.current, alive = () => epoch === lifetime.current;
    pending.current = true;
    try {
      if (!item) {
        const host = latestHostCommands.current.find(item => item.id === id);
        if (host?.enabled) await host.run();
      } else if (item.enabled) {
        if (item.confirmationCommand?.kind === "session.confirmMerge") {latestHost.current.open({id: "mergeConfirmation", args: {command: item.confirmationCommand, origin: "finder"}}); return;}
        const operation = item.operation;
        if (operation?.kind === "editColorTheme") {
          onEditColorTheme?.();
        } else if (operation?.kind === "formatPainter") {
          onOutcome(controller.startFormatPainting());
        } else if (operation?.kind === "formulaSuggestion") {
          session.startFormulaSuggestion(operation.function);
        } else if (operation?.kind === "history") {
          const result = await controller.dispatch({kind: operation.direction});
          if (alive()) onOutcome(result);
        } else if (operation?.kind === "clipboard") {
          const result = await runWorkbookContextClipboard(operation.mode, controller, () => {
            const next = session.snapshot();
            return alive() && next.activeSheetId === current.activeSheetId && next.selection === current.selection
              && next.workbook.revision === current.workbook.revision && next.editing === current.editing;
          }, returnFocusToSheet);
          if (alive()) onOutcome(result);
        } else if (operation?.kind === "openHyperlink") {
          const destination = operation.destination;
          if (destination.kind === "external") openSafeHyperlinkUrl(destination.url);
          else session.select(destination.sheetId, destination.selection);
        } else if (item.command) {
          const result = await session.execute(item.command);
          if (alive()) onOutcome(result);
        }
      }
    } catch (error) {if (alive()) onError(error);}
    finally {if (alive()) pending.current = false;}
  };
  // Menu and finder shortcut labels come from the shortcut tables (one chord per command).
  const commands = catalog ? [...getWorkbookCommandFinderItems(catalog.items, displayLanguage), ...hostCommands.map(({run: _run, ...item}) => item)]
    .map(item => {
      // The finder ends a label with "…" exactly as the menu bar does (`opensSurface`).
      const shortcut = getWorkbookShortcutLabel(item.id, platform), label = appMenuLabel(item.label, APP_MENU_SURFACE_COMMANDS.has(item.id));
      return shortcut ? {...item, label, shortcut} : {...item, label};
    }) : [];
  const menuCommands: AppMenuCommand[] = commands.map(command => {
    const semantic = catalog?.items.find(item => item.id === command.id);
    const host = hostCommands.find(item => item.id === command.id);
    const radioGroup = command.id.startsWith("format-number-") ? "number-format"
      : command.id.startsWith("format-font-size-") ? "font-size" : command.id.startsWith("wrap-") ? "wrap"
      : ["align-left", "align-center", "align-right"].includes(command.id) ? "horizontal-align"
      : ["align-top", "align-middle", "align-bottom"].includes(command.id) ? "vertical-align" : host?.radioGroup;
    return {...command, checked: semantic?.active ?? host?.checked, radioGroup,
      run: () => {returnFocusToSheet(); void execute(command.id);}};
  });
  return <>
    {renderMenuBar ? renderMenuBar(<AppMenuBarContent commands={menuCommands} sources={menuSources} t={t} onOpenChange={setMenuOpen} />) : null}
    <CommandFinder open={open} commands={commands} displayLanguage={displayLanguage}
      onClose={() => {onClose(); returnFocusToSheet();}} onExecute={id => {void execute(id);}} />
    {confirmation ? <WorkbookMergeConfirmation session={session} command={confirmation} displayLanguage={displayLanguage}
      onOutcome={onOutcome} onError={onError} onClose={() => host.close("mergeConfirmation")} onReturnFocus={returnFocusToSheet} /> : null}
  </>;
}
