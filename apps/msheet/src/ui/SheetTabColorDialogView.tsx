import {
  useRef,
  useState,
  type KeyboardEvent,
} from "react";
import { COLOR_PRESETS } from "./color-picker-primitives";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {InlineError} from "./kit/InlineError";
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
const TAB_COLOR_RADIO_OPTIONS: readonly (string | undefined)[] = [
  undefined,
  ...COLOR_PRESETS,
];

export function SheetTabColorDialogView({
  model,
  onClose,
  onSubmit, displayLanguage, onReturnFocus,
}: SheetTabColorDialogViewProps) {
  const {t} = getUiStrings(displayLanguage);
  const dialog = useRef<ModalDialogHandle>(null);
  const initialFocusRef = useRef<HTMLElement>(null);
  const radioRefs = useRef<Array<HTMLButtonElement | null>>([]);
  const [selectedColor, setSelectedColor] = useState<string | undefined>(model.color);
  const [customColor, setCustomColor] = useState(model.color ?? DEFAULT_CUSTOM_COLOR);
  const submission = useSessionSubmit<boolean>({toError: () => true}), {busy: pending, error: failed, setError: setFailed} = submission;
  const changed = selectedColor !== model.color;

  const captureInitialFocus = (node: HTMLElement | null, color?: string) => {
    if (node && selectedColor === color) initialFocusRef.current = node;
  };
  const selectRadioAt = (index: number) => {
    const option = TAB_COLOR_RADIO_OPTIONS[index];
    setSelectedColor(option);
    setFailed(undefined);
    radioRefs.current[index]?.focus();
  };
  const handleRadioKeyDown = (
    event: KeyboardEvent<HTMLButtonElement>,
    index: number,
  ) => {
    let nextIndex: number | null = null;
    if (event.key === "ArrowRight" || event.key === "ArrowDown") {
      nextIndex = (index + 1) % TAB_COLOR_RADIO_OPTIONS.length;
    } else if (event.key === "ArrowLeft" || event.key === "ArrowUp") {
      nextIndex = (
        index - 1 + TAB_COLOR_RADIO_OPTIONS.length
      ) % TAB_COLOR_RADIO_OPTIONS.length;
    } else if (event.key === "Home") {
      nextIndex = 0;
    } else if (event.key === "End") {
      nextIndex = TAB_COLOR_RADIO_OPTIONS.length - 1;
    }
    if (nextIndex === null) return;
    event.preventDefault();
    selectRadioAt(nextIndex);
  };
  const selectedPresetIndex = selectedColor
    ? COLOR_PRESETS.indexOf(selectedColor)
    : -1;
  const noColorTabStop = selectedColor === undefined || selectedPresetIndex < 0;

  return (
    <ModalDialog
      ref={dialog}
      title={t("sheet.tabColorTitle")}
      description={t("sheet.tabColorDescription", { name: model.sheetName })}
      testId="sheet-tab-color-dialog"
      size="lg"
      initialFocusRef={initialFocusRef}
      onClose={onClose}
      onReturnFocus={onReturnFocus}
      onSubmit={() => {
        if (!changed) return;
        void submission.run(() => onSubmit(selectedColor)).then(ok => {
          if (ok) dialog.current?.close(); else if (ok === false) setFailed(true);
        });
      }}
      footer={<>
        <Button onClick={() => dialog.current?.close()}>{t("sheet.cancel")}</Button>
        <Button type="submit" variant="primary" data-testid="sheet-tab-color-submit" disabled={!changed || pending}>{t("sheet.tabColorApply")}</Button>
      </>}
    >
        <div
          role="radiogroup"
          aria-label={t("sheet.tabColorPalette")}
          className="mt-4"
        >
          <button
            ref={(node) => {
              radioRefs.current[0] = node;
              captureInitialFocus(node, undefined);
            }}
            type="button"
            role="radio"
            aria-checked={selectedColor === undefined}
            aria-label={t("sheet.tabColorNone")}
            tabIndex={noColorTabStop ? 0 : -1}
            data-testid="sheet-tab-color-none"
            className={`flex h-control-lg w-full items-center gap-2 rounded-popover border bg-surface px-3 text-left text-control font-medium text-fg-secondary outline-none focus-visible:ring-2 focus-visible:ring-focus/40 ${
              selectedColor === undefined
                ? "border-accent ring-2 ring-accent/25"
                : "border-border-strong hover:border-fg-muted"
            }`}
            onClick={() => {
              setSelectedColor(undefined);
              setFailed(undefined);
            }}
            onKeyDown={(event) => handleRadioKeyDown(event, 0)}
          >
            <span className="relative h-5 w-5 rounded border border-border-strong bg-surface" aria-hidden>
              <span className="absolute left-1/2 top-1/2 h-px w-5 -translate-x-1/2 -translate-y-1/2 -rotate-45 bg-danger" />
            </span>
            {t("sheet.tabColorNone")}
          </button>
          <div className="mt-3 grid grid-cols-9 gap-1 sm:gap-2">
            {COLOR_PRESETS.map((color, index) => (
              <button
                key={color}
                ref={(node) => {
                  radioRefs.current[index + 1] = node;
                  captureInitialFocus(node, color);
                }}
                type="button"
                role="radio"
                aria-checked={selectedColor === color}
                aria-label={t("sheet.tabColorSwatch", { color })}
                tabIndex={selectedColor === color ? 0 : -1}
                data-color={color}
                data-testid="sheet-tab-color-swatch"
                className={`h-7 w-full rounded-md border sm:h-8 outline-none focus-visible:ring-2 focus-visible:ring-focus/40 ${
                  selectedColor === color
                    ? "border-accent ring-2 ring-accent/35"
                    : "border-fg/10 hover:border-fg-muted"
                }`}
                style={{ backgroundColor: color }}
                onClick={() => {
                  setSelectedColor(color);
                  setFailed(undefined);
                }}
                onKeyDown={(event) => handleRadioKeyDown(event, index + 1)}
              />
            ))}
          </div>
        </div>

        <label className="mt-4 flex items-center justify-between gap-3 rounded-popover border border-border px-3 py-2 text-control font-medium text-fg-secondary">
          <span>{t("sheet.tabColorCustom")}</span>
          <input
            ref={(node) => {
              if (node && model.color && !COLOR_PRESETS.includes(model.color)) {
                initialFocusRef.current = node;
              }
            }}
            type="color"
            value={customColor}
            data-testid="sheet-tab-color-custom"
            className="h-8 w-12 cursor-pointer rounded border border-border-strong bg-surface p-0.5"
            onChange={(event) => {
              setCustomColor(event.target.value);
              setSelectedColor(event.target.value);
              setFailed(undefined);
            }}
            onClick={() => {
              setSelectedColor(customColor);
              setFailed(undefined);
            }}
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
