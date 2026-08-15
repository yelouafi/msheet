import {
  useRef,
  useState,
} from "react";
import {
  ChevronRightIcon,
  CopyIcon,
  CutIcon,
  PasteColumnWidthsIcon,
  PasteFormatsIcon,
  PasteFormulasIcon,
  PasteIcon,
  PasteSpecialIcon,
  PasteValidationIcon,
  PasteValuesIcon,
} from "./icons";
import type {
  GridContextMenuCommand,
  GridContextMenuCommandItem,
  GridContextMenuCommandItemKind,
  GridContextMenuCommandDispatcher,
  GridContextMenuPasteSpecialItem,
  GridContextMenuSection,
} from "./grid-context-menu-types";
import {
  GridContextMenuButton,
  GridContextMenuIcon,
  GridContextMenuSeparator,
} from "./grid-context-menu-primitives";
import type { SpreadsheetPasteSpecialMode } from "./spreadsheet-ui-session";
import {
  GRID_CONTEXT_MENU_PASTE_SPECIAL_SUBMENU_MIN_WIDTH,
} from "./grid-context-menu-layout";
import { useGridContextMenuSubmenuPosition } from "./use-grid-context-menu-submenu-position";
import { useUiStrings } from "./ui-i18n";
import { getSpreadsheetSemanticCommandId } from "./spreadsheet-command-ids";

function runContextMenuCommand(
  dispatchCommand: GridContextMenuCommandDispatcher,
  command: GridContextMenuCommand,
  onClose: () => void,
) {
  dispatchCommand(command);
  onClose();
}

function getCommandItem(
  section: GridContextMenuSection,
  kind: GridContextMenuCommandItemKind,
): GridContextMenuCommandItem | null {
  return section.items.find((item): item is GridContextMenuCommandItem => item.kind === kind)
    ?? null;
}

function getPasteSpecialItem(
  section: GridContextMenuSection,
): GridContextMenuPasteSpecialItem | null {
  return section.items.find((item): item is GridContextMenuPasteSpecialItem =>
    item.kind === "pasteSpecial"
  ) ?? null;
}

function getPasteSpecialIcon(mode: SpreadsheetPasteSpecialMode) {
  switch (mode) {
    case "values":
      return <PasteValuesIcon />;
    case "formats":
      return <PasteFormatsIcon />;
    case "formula":
      return <PasteFormulasIcon />;
    case "validation":
      return <PasteValidationIcon />;
    case "column-width":
      return <PasteColumnWidthsIcon />;
  }
}

export function GridContextMenuClipboardSection({
  clipboardMode,
  section,
  onClose,
  onOpenPasteSpecial,
  dispatchCommand,
}: {
  clipboardMode: "copy" | "cut" | null;
  section: GridContextMenuSection;
  onClose: () => void;
  onOpenPasteSpecial: () => void;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const pasteSpecialRef = useRef<HTMLDivElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
  const [submenuOpen, setSubmenuOpen] = useState(false);
  const submenuPosition = useGridContextMenuSubmenuPosition({
    fallbackWidth: GRID_CONTEXT_MENU_PASTE_SPECIAL_SUBMENU_MIN_WIDTH,
    open: submenuOpen,
    submenuRef,
    triggerRef: pasteSpecialRef,
  });
  const cutItem = getCommandItem(section, "cut");
  const copyItem = getCommandItem(section, "copy");
  const pasteItem = getCommandItem(section, "paste");
  const insertClipboardItem = getCommandItem(section, "insertClipboardCells");
  const pasteSpecialItem = getPasteSpecialItem(section);
  const canPasteSpecial = !!pasteSpecialItem?.enabled;
  const insertClipboardLabel = clipboardMode === "cut"
    ? t("contextMenu.insertCutCells")
    : t("contextMenu.insertCopiedCells");

  const getPasteSpecialLabel = (mode: SpreadsheetPasteSpecialMode) => {
    switch (mode) {
      case "values":
        return t("toolbar.pasteSpecial.values");
      case "formats":
        return t("toolbar.pasteSpecial.formats");
      case "formula":
        return t("toolbar.pasteSpecial.formulas");
      case "validation":
        return t("toolbar.pasteSpecial.validation");
      case "column-width":
        return t("toolbar.pasteSpecial.columnWidths");
    }
  };

  return (
    <>
      {cutItem ? (
        <GridContextMenuButton
          commandId={getSpreadsheetSemanticCommandId(cutItem.command)}
          disabled={!cutItem.enabled}
          icon={<CutIcon />}
          testId="grid-context-menu-cut"
          onClick={() => {
            if (!cutItem.enabled) return;
            runContextMenuCommand(dispatchCommand, cutItem.command, onClose);
          }}
        >
          {t("toolbar.cut")}
        </GridContextMenuButton>
      ) : null}
      {copyItem ? (
        <GridContextMenuButton
          commandId={getSpreadsheetSemanticCommandId(copyItem.command)}
          disabled={!copyItem.enabled}
          icon={<CopyIcon />}
          testId="grid-context-menu-copy"
          onClick={() => {
            if (!copyItem.enabled) return;
            runContextMenuCommand(dispatchCommand, copyItem.command, onClose);
          }}
        >
          {t("toolbar.copy")}
        </GridContextMenuButton>
      ) : null}
      {pasteItem ? (
        <GridContextMenuButton
          commandId={getSpreadsheetSemanticCommandId(pasteItem.command)}
          disabled={!pasteItem.enabled}
          icon={<PasteIcon />}
          testId="grid-context-menu-paste"
          onClick={() => {
            if (!pasteItem.enabled) return;
            runContextMenuCommand(dispatchCommand, pasteItem.command, onClose);
          }}
        >
          {t("toolbar.paste")}
        </GridContextMenuButton>
      ) : null}
      {insertClipboardItem ? (
        <GridContextMenuButton
          commandId={getSpreadsheetSemanticCommandId(insertClipboardItem.command)}
          disabled={!insertClipboardItem.enabled}
          icon={<PasteIcon />}
          testId="grid-context-menu-insert-clipboard-cells"
          onClick={() => {
            if (!insertClipboardItem.enabled) return;
            runContextMenuCommand(dispatchCommand, insertClipboardItem.command, onClose);
          }}
        >
          {insertClipboardLabel}
        </GridContextMenuButton>
      ) : null}
      <GridContextMenuSeparator />
      <div
        ref={pasteSpecialRef}
        className="relative"
        onMouseEnter={() => {
          if (!canPasteSpecial) return;
          setSubmenuOpen(true);
        }}
        onMouseLeave={() => setSubmenuOpen(false)}
        onFocusCapture={() => {
          if (!canPasteSpecial) return;
          setSubmenuOpen(true);
        }}
        onBlurCapture={(event) => {
          if (event.currentTarget.contains(event.relatedTarget as Node | null)) return;
          setSubmenuOpen(false);
        }}
      >
        <button
          type="button"
          data-testid="grid-context-menu-paste-special-trigger"
          role="menuitem"
          aria-haspopup="true"
          aria-expanded={submenuOpen}
          disabled={!canPasteSpecial}
          className={`flex w-full items-center justify-between rounded px-2 py-1.5 text-left text-[13px] ${
            canPasteSpecial
              ? submenuOpen
                ? "bg-gray-100 text-gray-700"
                : "text-gray-700 hover:bg-gray-100"
              : "cursor-not-allowed text-gray-400"
          }`}
          onKeyDown={(event) => {
            if (!canPasteSpecial) return;
            if (event.key === "ArrowRight" || event.key === "Enter" || event.key === " ") {
              event.preventDefault();
              setSubmenuOpen(true);
            }
            if (event.key === "ArrowLeft") {
              event.preventDefault();
              setSubmenuOpen(false);
            }
          }}
        >
          <span className="flex min-w-0 flex-1 items-center gap-2">
            <GridContextMenuIcon disabled={!canPasteSpecial}>
              <PasteSpecialIcon />
            </GridContextMenuIcon>
            <span className="min-w-0 flex-1">{t("toolbar.pasteSpecial")}</span>
          </span>
          <ChevronRightIcon className="text-gray-400" />
        </button>
        {submenuOpen && pasteSpecialItem?.enabled ? (
          <div
            ref={submenuRef}
            data-testid="grid-context-menu-paste-special"
            role="menu"
            aria-label={t("toolbar.pasteSpecialOptions")}
            className="absolute z-[71] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
            style={{
              left: `${submenuPosition.left}px`,
              minWidth: `${GRID_CONTEXT_MENU_PASTE_SPECIAL_SUBMENU_MIN_WIDTH}px`,
              top: `${submenuPosition.top}px`,
            }}
          >
            <GridContextMenuButton
              disabled={!canPasteSpecial}
              icon={<PasteSpecialIcon />}
              testId="grid-context-menu-paste-special-more-options"
              onClick={() => {
                if (!canPasteSpecial) return;
                onClose();
                onOpenPasteSpecial();
              }}
            >
              {t("pasteSpecial.moreOptions")}
            </GridContextMenuButton>
            <GridContextMenuSeparator />
            {pasteSpecialItem.items.map((item) => (
              <GridContextMenuButton
                key={item.mode}
                commandId={getSpreadsheetSemanticCommandId(item.command)}
                disabled={!item.enabled}
                icon={getPasteSpecialIcon(item.mode)}
                testId={`grid-context-menu-paste-special-${item.mode}`}
                onClick={() => {
                  if (!item.enabled) return;
                  runContextMenuCommand(
                    dispatchCommand,
                    item.command,
                    onClose,
                  );
                }}
              >
                {getPasteSpecialLabel(item.mode)}
              </GridContextMenuButton>
            ))}
          </div>
        ) : null}
      </div>
    </>
  );
}
