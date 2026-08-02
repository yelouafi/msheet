import {
  CopyIcon,
  CutIcon,
  RedoIcon,
  UndoIcon,
} from "./icons";
import {
  readTextFromBrowserClipboard,
  writeTextToBrowserClipboard,
} from "./clipboard-commands";
import { PasteSpecialPicker } from "./toolbar-paste-special-picker";
import {
  Separator,
  ToolButton,
} from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";
import type { ToolbarHistoryClipboardModel } from "./use-toolbar-history-clipboard-model";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { publishUiFeedback } from "../ui-feedback";

interface ToolbarHistoryClipboardSectionProps {
  compact?: boolean;
  model: ToolbarHistoryClipboardModel;
}

export function ToolbarHistoryClipboardSection({
  compact = false,
  model,
}: ToolbarHistoryClipboardSectionProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const {
    commands,
    viewModel,
  } = model;
  const {
    hasClipboard,
    isEditing,
  } = viewModel;
  const dispatchAndReturnFocus = (command: Parameters<typeof commands.dispatchCommand>[0]) => {
    const result = commands.dispatchCommand(command);
    if (result.handled) returnFocusToGrid();
    return result;
  };
  const copy = () => {
    const result = dispatchAndReturnFocus(commands.copyCommand);
    if (result.clipboardText !== undefined) {
      writeTextToBrowserClipboard(result.clipboardText);
      publishUiFeedback({ code: "copied" });
    }
  };
  const cut = () => {
    const result = dispatchAndReturnFocus(commands.cutCommand);
    if (result.clipboardText !== undefined) {
      writeTextToBrowserClipboard(result.clipboardText);
      publishUiFeedback({ code: "cut" });
    }
  };
  const paste = () => {
    const result = commands.dispatchCommand(commands.pasteCommand);
    if (result.handled) {
      publishUiFeedback({ code: "pasted" });
      returnFocusToGrid();
      return;
    }
    readTextFromBrowserClipboard((text) => {
      const pasted = commands.dispatchCommand(commands.createPasteTextCommand(text));
      if (pasted.handled) publishUiFeedback({ code: "pasted" });
    });
    returnFocusToGrid();
  };

  return (
    <>
      <ToolButton
        title={`${t("toolbar.undo")} (Ctrl+Z)`}
        onClick={() => dispatchAndReturnFocus(commands.undoCommand)}
      >
        <UndoIcon />
      </ToolButton>
      <ToolButton
        title={`${t("toolbar.redo")} (Ctrl+Shift+Z)`}
        onClick={() => dispatchAndReturnFocus(commands.redoCommand)}
      >
        <RedoIcon />
      </ToolButton>
      <Separator />

      {!compact ? (
        <>
          <ToolButton title={t("toolbar.copy")} onClick={copy} disabled={isEditing}>
            <CopyIcon />
          </ToolButton>
          <ToolButton title={t("toolbar.cut")} onClick={cut} disabled={isEditing}>
            <CutIcon />
          </ToolButton>
        </>
      ) : null}
      <PasteSpecialPicker
        disabled={isEditing}
        canPasteSpecial={hasClipboard}
        onPaste={paste}
        onPasteSpecial={(mode) => {
          const result = dispatchAndReturnFocus(commands.createPasteSpecialCommand(mode));
          if (result.handled) publishUiFeedback({ code: "pasted" });
        }}
      />
      <Separator />
    </>
  );
}
