import {
  CopyIcon,
  CutIcon,
  FormatPainterIcon,
  RedoIcon,
  UndoIcon,
} from "./icons";
import { PasteSpecialPicker } from "./toolbar-paste-special-picker";
import {
  Separator,
  ToolButton,
} from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";
import type { ToolbarHistoryClipboardViewModel } from "./use-toolbar-history-clipboard-model";
import {
  getSpreadsheetCommand,
  type SpreadsheetCommandRegistryItem,
} from "./use-spreadsheet-command-registry";

interface ToolbarHistoryClipboardSectionProps {
  commands: readonly SpreadsheetCommandRegistryItem[];
  compact?: boolean;
  condensed?: boolean;
  viewModel: ToolbarHistoryClipboardViewModel;
}

export function ToolbarHistoryClipboardSection({
  commands,
  compact = false,
  condensed = false,
  viewModel,
}: ToolbarHistoryClipboardSectionProps) {
  const { t } = useUiStrings();
  const {
    canFormatPaint,
    formatPainterActive,
    hasClipboard,
    isEditing,
  } = viewModel;
  const run = (id: string) => getSpreadsheetCommand(commands, id)?.run();

  return (
    <>
      <ToolButton
        title={`${t("toolbar.undo")} (Ctrl+Z)`}
        commandId="undo"
        onClick={() => run("undo")}
      >
        <UndoIcon />
      </ToolButton>
      <ToolButton
        title={`${t("toolbar.redo")} (Ctrl+Shift+Z)`}
        commandId="redo"
        onClick={() => run("redo")}
      >
        <RedoIcon />
      </ToolButton>
      <Separator />

      {!compact ? (
        <>
          <ToolButton title={t("toolbar.copy")} commandId="copy" onClick={() => run("copy")} disabled={isEditing}>
            <CopyIcon />
          </ToolButton>
          <ToolButton title={t("toolbar.cut")} commandId="cut" onClick={() => run("cut")} disabled={isEditing}>
            <CutIcon />
          </ToolButton>
        </>
      ) : null}
      {!condensed ? (
        <>
          <ToolButton
            title={t("toolbar.formatPainter")}
            commandId="format-painter"
            onClick={() => run("format-painter")}
            active={formatPainterActive}
            pressed={formatPainterActive}
            disabled={!canFormatPaint}
          >
            <FormatPainterIcon />
          </ToolButton>
          <PasteSpecialPicker
            disabled={isEditing}
            canPasteSpecial={hasClipboard}
            onPaste={() => run("paste")}
            onPasteSpecial={(mode) => run(`paste-special-${mode}`)}
          />
        </>
      ) : null}
      <Separator />
    </>
  );
}
