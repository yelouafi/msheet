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
import type { ToolbarClipboardStoreBridge } from "./use-toolbar-clipboard-store-bridge";
import type { ToolbarHistoryStoreBridge } from "./use-toolbar-history-store-bridge";

interface ToolbarHistoryClipboardSectionProps {
  clipboard: ToolbarClipboardStoreBridge;
  disabled: boolean;
  history: ToolbarHistoryStoreBridge;
  onCopy: () => void;
  onCut: () => void;
  onPaste: () => void;
}

export function ToolbarHistoryClipboardSection({
  clipboard,
  disabled,
  history,
  onCopy,
  onCut,
  onPaste,
}: ToolbarHistoryClipboardSectionProps) {
  const { t } = useUiStrings();

  return (
    <>
      <ToolButton title={`${t("toolbar.undo")} (Ctrl+Z)`} onClick={history.undo}>
        <UndoIcon />
      </ToolButton>
      <ToolButton title={`${t("toolbar.redo")} (Ctrl+Shift+Z)`} onClick={history.redo}>
        <RedoIcon />
      </ToolButton>
      <Separator />

      <ToolButton title={t("toolbar.copy")} onClick={onCopy} disabled={disabled}>
        <CopyIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.cut")} onClick={onCut} disabled={disabled}>
        <CutIcon />
      </ToolButton>
      <PasteSpecialPicker
        disabled={disabled}
        canPasteSpecial={clipboard.hasClipboard}
        onPaste={onPaste}
        onPasteSpecial={clipboard.pasteSpecial}
      />
      <Separator />
    </>
  );
}
