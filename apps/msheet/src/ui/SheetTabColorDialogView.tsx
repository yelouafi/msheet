import {useRef, useState} from "react";
import {COLOR_PRESETS} from "./controls/color-picker-primitives";
import {normalizeDocumentColor} from "./spreadsheet-ui-session";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {InlineError} from "./kit/InlineError";
import {SwatchGrid} from "./kit/SwatchGrid";
import {useSessionSubmit} from "./kit/use-session-submit";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export interface SheetTabColorDialogViewProps {
  model: {sheetName: string; color?: string};
  displayLanguage?: DisplayLanguageSetting;
  onReturnFocus?: () => void;
  onClose(): void;
  onSubmit(color?: string): boolean | Promise<boolean>;
}

const DEFAULT_CUSTOM_COLOR = "#107c41";

/**
 * The sheet tab color: the current color (or "No tab color") starts checked and focused; a color outside the palette
 * starts in the custom color input. Apply with the current choice unchanged just closes.
 */
export function SheetTabColorDialogView({
  model,
  onClose,
  onSubmit, displayLanguage, onReturnFocus,
}: SheetTabColorDialogViewProps) {
  const {t} = getUiStrings(displayLanguage);
  const dialog = useRef<ModalDialogHandle>(null);
  const current = model.color ? normalizeDocumentColor(model.color) ?? model.color : undefined;
  const custom = current !== undefined && !COLOR_PRESETS.includes(current);
  const initialFocusRef = useRef<HTMLElement | null>(null), swatchFocus = useRef<HTMLButtonElement | null>(null);
  const [selectedColor, setSelectedColor] = useState<string | undefined>(current);
  const [customColor, setCustomColor] = useState(current ?? DEFAULT_CUSTOM_COLOR);
  const submission = useSessionSubmit<boolean>({toError: () => true}), {busy: pending, error: failed, setError: setFailed} = submission;
  const choose = (color: string | undefined) => {setSelectedColor(color); setFailed(undefined);};

  return (
    <ModalDialog
      ref={dialog}
      title={t("sheet.tabColorTitle")}
      description={t("sheet.tabColorDescription", { name: model.sheetName })}
      testId="sheet-tab-color-dialog"
      size="lg"
      initialFocusRef={custom ? initialFocusRef : swatchFocus}
      onClose={onClose}
      onReturnFocus={onReturnFocus}
      onSubmit={() => {
        if (selectedColor === current) {dialog.current?.close(); return;}
        void submission.run(() => onSubmit(selectedColor)).then(ok => {
          if (ok) dialog.current?.close(); else if (ok === false) setFailed(true);
        });
      }}
      footer={<>
        <Button onClick={() => dialog.current?.close()}>{t("sheet.cancel")}</Button>
        <Button type="submit" variant="primary" data-testid="sheet-tab-color-submit" disabled={pending}>{t("sheet.tabColorApply")}</Button>
      </>}
    >
        <div role="radiogroup" aria-label={t("sheet.tabColorPalette")} className="mt-4">
          {/* A custom color checks no swatch (and not "No tab color"). */}
          <SwatchGrid colors={COLOR_PRESETS} selected={selectedColor === undefined || COLOR_PRESETS.includes(selectedColor) ? selectedColor : ""}
            label={color => t("sheet.tabColorSwatch", { color })} onSelect={choose}
            none={{label: t("sheet.tabColorNone"), testId: "sheet-tab-color-none"}} swatchTestId="sheet-tab-color-swatch"
            initialFocusRef={swatchFocus} />
        </div>

        <label className="mt-4 flex items-center justify-between gap-3 rounded-popover border border-border px-3 py-2 text-control font-medium text-fg-secondary">
          <span>{t("sheet.tabColorCustom")}</span>
          <input
            ref={(node) => {initialFocusRef.current = node;}}
            type="color"
            value={customColor}
            data-testid="sheet-tab-color-custom"
            className="h-8 w-12 cursor-pointer rounded border border-border-strong bg-surface p-0.5"
            onChange={(event) => {
              setCustomColor(event.target.value);
              choose(event.target.value);
            }}
            onClick={() => choose(customColor)}
          />
        </label>

        {failed ? (
          <InlineError className="mt-3 rounded-popover bg-danger-subtle px-3 py-2">
            {t("sheet.tabColorFailed")}
          </InlineError>
        ) : null}
    </ModalDialog>
  );
}
