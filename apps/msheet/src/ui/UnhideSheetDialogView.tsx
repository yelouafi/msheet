import {useMountedRef} from "./use-mounted-ref";
import { useRef, useState } from "react";
import { useModalFocus } from "./use-modal-focus";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export interface UnhideSheetDialogViewProps {
  hiddenSheets: readonly {id: string; name: string}[];
  displayLanguage?: DisplayLanguageSetting;
  onReturnFocus?: () => void;
  onClose(): void;
  onSubmit(sheetId: string): boolean | Promise<boolean>;
}

export function UnhideSheetDialogView({
  hiddenSheets,
  onClose,
  onSubmit, displayLanguage, onReturnFocus,
}: UnhideSheetDialogViewProps) {
  const {t} = getUiStrings(displayLanguage);
  const dialogRef = useRef<HTMLFormElement>(null);
  const selectRef = useRef<HTMLSelectElement>(null);
  const [sheetId, setSheetId] = useState(hiddenSheets[0]?.id ?? "");
  const [failed, setFailed] = useState(false), [pending, setPending] = useState(false);
  const busy = useRef(false), active = useMountedRef();

  const { closeAndRestoreFocus: closeDialog } = useModalFocus({
    containerRef: dialogRef,
    initialFocusRef: selectRef,
    onClose,
    onReturnFocus: onReturnFocus,
  });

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
        aria-label={t("sheet.unhideTitle")}
        data-testid="unhide-sheet-dialog"
        className="w-full max-w-[400px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          if (!sheetId || busy.current) return;
          busy.current = true; setPending(true); setFailed(false);
          void Promise.resolve().then(() => onSubmit(sheetId)).then(ok => {
            if (active.current) {if (ok) closeDialog(); else setFailed(true);}
          }).catch(() => {if (active.current) setFailed(true);})
            .finally(() => {busy.current = false; if (active.current) setPending(false);});
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("sheet.unhideTitle")}
        </h2>
        <p className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("sheet.unhideDescription")}
        </p>

        <label className="mt-4 block text-[12px] font-medium text-gray-700">
          {t("sheet.unhideSelection")}
          <select
            ref={selectRef}
            data-testid="unhide-sheet-select"
            className="mt-1 h-9 w-full rounded-lg border border-gray-300 bg-white px-3 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
            value={sheetId}
            onChange={(event) => {
              setSheetId(event.target.value);
              setFailed(false);
            }}
          >
            {hiddenSheets.map((sheet) => (
              <option key={sheet.id} value={sheet.id}>{sheet.name}</option>
            ))}
          </select>
        </label>

        {failed ? (
          <p role="alert" className="mt-3 rounded-lg bg-red-50 px-3 py-2 text-[12px] text-red-700">
            {t("sheet.unhideFailed")}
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
            data-testid="unhide-sheet-submit" disabled={pending || !hiddenSheets.some(sheet => sheet.id === sheetId)}
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800"
          >
            {t("sheet.unhide")}
          </button>
        </div>
      </form>
    </div>
  );
}
