import {useMountedRef} from "./use-mounted-ref";
import {
  useRef,
  useState,
  type KeyboardEvent,
} from "react";
import { COLOR_PRESETS } from "./color-picker-primitives";
import { useModalFocus } from "./use-modal-focus";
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
  const dialogRef = useRef<HTMLFormElement>(null);
  const initialFocusRef = useRef<HTMLElement>(null);
  const radioRefs = useRef<Array<HTMLButtonElement | null>>([]);
  const [selectedColor, setSelectedColor] = useState<string | undefined>(model.color);
  const [customColor, setCustomColor] = useState(model.color ?? DEFAULT_CUSTOM_COLOR);
  const [failed, setFailed] = useState(false), [pending, setPending] = useState(false);
  const busy = useRef(false), active = useMountedRef();
  const changed = selectedColor !== model.color;

  const { closeAndRestoreFocus: closeDialog } = useModalFocus({
    containerRef: dialogRef,
    initialFocusRef,
    onClose,
    onReturnFocus: onReturnFocus,
  });

  const captureInitialFocus = (node: HTMLElement | null, color?: string) => {
    if (node && selectedColor === color) initialFocusRef.current = node;
  };
  const selectRadioAt = (index: number) => {
    const option = TAB_COLOR_RADIO_OPTIONS[index];
    setSelectedColor(option);
    setFailed(false);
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
    <div
      className="fixed inset-0 z-[120] flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeDialog();
      }}
    >
      <form
        ref={dialogRef}
        role="dialog"
        aria-modal="true"
        aria-labelledby="sheet-tab-color-title"
        aria-describedby="sheet-tab-color-description"
        data-testid="sheet-tab-color-dialog"
        className="w-full max-w-[430px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          if (!changed || busy.current) return;
          busy.current = true; setPending(true); setFailed(false);
          void Promise.resolve().then(() => onSubmit(selectedColor)).then(ok => {
            if (active.current) {if (ok) closeDialog(); else setFailed(true);}
          }).catch(() => {if (active.current) setFailed(true);})
            .finally(() => {busy.current = false; if (active.current) setPending(false);});
        }}
      >
        <h2 id="sheet-tab-color-title" className="text-[18px] font-semibold text-gray-900">
          {t("sheet.tabColorTitle")}
        </h2>
        <p id="sheet-tab-color-description" className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("sheet.tabColorDescription", { name: model.sheetName })}
        </p>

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
            className={`flex h-9 w-full items-center gap-2 rounded-lg border bg-white px-3 text-left text-[12px] font-medium text-gray-700 outline-none focus-visible:ring-2 focus-visible:ring-green-700/40 ${
              selectedColor === undefined
                ? "border-green-700 ring-2 ring-green-700/25"
                : "border-gray-300 hover:border-gray-500"
            }`}
            onClick={() => {
              setSelectedColor(undefined);
              setFailed(false);
            }}
            onKeyDown={(event) => handleRadioKeyDown(event, 0)}
          >
            <span className="relative h-5 w-5 rounded border border-gray-300 bg-white" aria-hidden>
              <span className="absolute left-1/2 top-1/2 h-px w-5 -translate-x-1/2 -translate-y-1/2 -rotate-45 bg-red-500" />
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
                className={`h-7 w-full rounded-md border sm:h-8 outline-none focus-visible:ring-2 focus-visible:ring-green-700/40 ${
                  selectedColor === color
                    ? "border-green-800 ring-2 ring-green-700/35"
                    : "border-black/10 hover:border-gray-600"
                }`}
                style={{ backgroundColor: color }}
                onClick={() => {
                  setSelectedColor(color);
                  setFailed(false);
                }}
                onKeyDown={(event) => handleRadioKeyDown(event, index + 1)}
              />
            ))}
          </div>
        </div>

        <label className="mt-4 flex items-center justify-between gap-3 rounded-lg border border-gray-200 px-3 py-2 text-[12px] font-medium text-gray-700">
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
            className="h-8 w-12 cursor-pointer rounded border border-gray-300 bg-white p-0.5"
            onChange={(event) => {
              setCustomColor(event.target.value);
              setSelectedColor(event.target.value);
              setFailed(false);
            }}
            onClick={() => {
              setSelectedColor(customColor);
              setFailed(false);
            }}
          />
        </label>

        {failed ? (
          <p role="alert" className="mt-3 rounded-lg bg-red-50 px-3 py-2 text-[12px] text-red-700">
            {t("sheet.tabColorFailed")}
          </p>
        ) : null}

        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={closeDialog}
          >
            {t("sheet.cancel")}
          </button>
          <button
            type="submit"
            data-testid="sheet-tab-color-submit"
            disabled={!changed || pending}
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800 disabled:cursor-not-allowed disabled:bg-gray-300"
          >
            {t("sheet.tabColorApply")}
          </button>
        </div>
      </form>
    </div>
  );
}
