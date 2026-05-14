import type {
  Dispatch,
  RefObject,
  SetStateAction,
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
  PasteValuesIcon,
} from "./icons";
import type {
  GridContextMenuCommand,
  GridContextMenuCommandDispatcher,
  GridContextMenuKind,
} from "./grid-context-menu-types";
import {
  GridContextMenuButton,
  GridContextMenuIcon,
  GridContextMenuSeparator,
} from "./grid-context-menu-primitives";
import type { SpreadsheetPasteSpecialMode } from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";

interface SubmenuPosition {
  left: number;
  top: number;
}

function runContextMenuCommand(
  dispatchCommand: GridContextMenuCommandDispatcher,
  command: GridContextMenuCommand,
  onClose: () => void,
) {
  dispatchCommand(command);
  onClose();
}

function getPasteSpecialModes(kind: GridContextMenuKind): readonly SpreadsheetPasteSpecialMode[] {
  return kind === "row"
    ? ["values", "formats", "formula"]
    : ["values", "formats", "formula", "column-width"];
}

function getPasteSpecialIcon(mode: SpreadsheetPasteSpecialMode) {
  switch (mode) {
    case "values":
      return <PasteValuesIcon />;
    case "formats":
      return <PasteFormatsIcon />;
    case "formula":
      return <PasteFormulasIcon />;
    case "column-width":
      return <PasteColumnWidthsIcon />;
  }
}

export function GridContextMenuClipboardSection({
  kind,
  canInsertClipboardCells,
  canPasteSpecial,
  clipboardMode,
  pasteSpecialRef,
  submenuRef,
  submenuOpen,
  submenuPosition,
  setSubmenuOpen,
  onClose,
  dispatchCommand,
}: {
  kind: GridContextMenuKind;
  canInsertClipboardCells: boolean;
  canPasteSpecial: boolean;
  clipboardMode: "copy" | "cut" | null;
  pasteSpecialRef: RefObject<HTMLDivElement | null>;
  submenuRef: RefObject<HTMLDivElement | null>;
  submenuOpen: boolean;
  submenuPosition: SubmenuPosition;
  setSubmenuOpen: Dispatch<SetStateAction<boolean>>;
  onClose: () => void;
  dispatchCommand: GridContextMenuCommandDispatcher;
}) {
  const { t } = useUiStrings();
  const insertClipboardLabel = clipboardMode === "cut"
    ? t("contextMenu.insertCutCells")
    : t("contextMenu.insertCopiedCells");
  const insertClipboardShift = kind === "column" ? "right" : "down";

  const getPasteSpecialLabel = (mode: SpreadsheetPasteSpecialMode) => {
    switch (mode) {
      case "values":
        return t("toolbar.pasteSpecial.values");
      case "formats":
        return t("toolbar.pasteSpecial.formats");
      case "formula":
        return t("toolbar.pasteSpecial.formulas");
      case "column-width":
        return t("toolbar.pasteSpecial.columnWidths");
    }
  };

  return (
    <>
      <GridContextMenuButton
        icon={<CutIcon />}
        testId="grid-context-menu-cut"
        onClick={() => {
          runContextMenuCommand(dispatchCommand, { kind: "cut" }, onClose);
        }}
      >
        {t("toolbar.cut")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<CopyIcon />}
        testId="grid-context-menu-copy"
        onClick={() => {
          runContextMenuCommand(dispatchCommand, { kind: "copy" }, onClose);
        }}
      >
        {t("toolbar.copy")}
      </GridContextMenuButton>
      <GridContextMenuButton
        icon={<PasteIcon />}
        testId="grid-context-menu-paste"
        onClick={() => {
          runContextMenuCommand(dispatchCommand, { kind: "paste" }, onClose);
        }}
      >
        {t("toolbar.paste")}
      </GridContextMenuButton>
      <GridContextMenuButton
        disabled={!canInsertClipboardCells}
        icon={<PasteIcon />}
        testId="grid-context-menu-insert-clipboard-cells"
        onClick={() => {
          if (!canInsertClipboardCells) return;
          runContextMenuCommand(
            dispatchCommand,
            { kind: "insertClipboardCells", shift: insertClipboardShift },
            onClose,
          );
        }}
      >
        {insertClipboardLabel}
      </GridContextMenuButton>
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
        {submenuOpen && canPasteSpecial ? (
          <div
            ref={submenuRef}
            data-testid="grid-context-menu-paste-special"
            role="menu"
            aria-label={t("toolbar.pasteSpecialOptions")}
            className="absolute z-[71] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
            style={{
              left: `${submenuPosition.left}px`,
              top: `${submenuPosition.top}px`,
              width: "172px",
            }}
          >
            {getPasteSpecialModes(kind).map((mode) => (
              <GridContextMenuButton
                key={mode}
                icon={getPasteSpecialIcon(mode)}
                testId={`grid-context-menu-paste-special-${mode}`}
                onClick={() => {
                  runContextMenuCommand(
                    dispatchCommand,
                    { kind: "pasteSpecial", mode },
                    onClose,
                  );
                }}
              >
                {getPasteSpecialLabel(mode)}
              </GridContextMenuButton>
            ))}
          </div>
        ) : null}
      </div>
    </>
  );
}
