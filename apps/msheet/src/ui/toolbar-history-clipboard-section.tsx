import {
  CopyIcon,
  CutIcon,
  RedoIcon,
  UndoIcon,
} from "./icons";
import { PasteSpecialPicker } from "./toolbar-paste-special-picker";
import {
  Separator,
  ToolButton,
} from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";
import type { ToolbarHistoryClipboardStoreBridge } from "./use-toolbar-history-clipboard-store-bridge";

interface ToolbarHistoryClipboardSectionProps {
  model: ToolbarHistoryClipboardStoreBridge;
}

export function ToolbarHistoryClipboardSection({
  model,
}: ToolbarHistoryClipboardSectionProps) {
  const { t } = useUiStrings();
  const {
    actions,
    viewModel,
  } = model;
  const {
    hasClipboard,
    isEditing,
  } = viewModel;

  return (
    <>
      <ToolButton title={`${t("toolbar.undo")} (Ctrl+Z)`} onClick={actions.undo}>
        <UndoIcon />
      </ToolButton>
      <ToolButton title={`${t("toolbar.redo")} (Ctrl+Shift+Z)`} onClick={actions.redo}>
        <RedoIcon />
      </ToolButton>
      <Separator />

      <ToolButton title={t("toolbar.copy")} onClick={actions.copy} disabled={isEditing}>
        <CopyIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.cut")} onClick={actions.cut} disabled={isEditing}>
        <CutIcon />
      </ToolButton>
      <PasteSpecialPicker
        disabled={isEditing}
        canPasteSpecial={hasClipboard}
        onPaste={actions.paste}
        onPasteSpecial={actions.pasteSpecial}
      />
      <Separator />
    </>
  );
}
