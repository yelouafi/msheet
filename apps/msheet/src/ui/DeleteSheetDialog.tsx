import { useRef } from "react";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useModalFocus } from "./use-modal-focus";
import { useUiStrings } from "./ui-i18n";

interface DeleteSheetDialogProps {
  name: string;
  onClose(): void;
  onConfirm(): void;
}

export function DeleteSheetDialog({
  name,
  onClose,
  onConfirm,
}: DeleteSheetDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const dialogRef = useRef<HTMLDivElement>(null);
  const cancelRef = useRef<HTMLButtonElement>(null);
  const { closeAndRestoreFocus: closeDialog } = useModalFocus({
    containerRef: dialogRef,
    initialFocusRef: cancelRef,
    onClose,
    onReturnFocus: returnFocusToGrid,
  });

  return (
    <div
      className="fixed inset-0 z-[120] flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeDialog();
      }}
    >
      <div
        ref={dialogRef}
        role="dialog"
        aria-modal="true"
        aria-label={t("sheet.deleteTitle")}
        className="w-full max-w-[380px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("sheet.deleteTitle")}
        </h2>
        <p className="mt-2 text-[13px] leading-5 text-gray-600">
          {t("sheet.deleteDescription", { name })}
        </p>
        <div className="mt-5 flex justify-end gap-2">
          <button
            ref={cancelRef}
            type="button"
            className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={closeDialog}
          >
            {t("sheet.cancel")}
          </button>
          <button
            type="button"
            className="rounded-lg bg-red-600 px-4 py-2 text-[13px] font-medium text-white hover:bg-red-700"
            onClick={() => {
              onConfirm();
              closeDialog();
            }}
          >
            {t("sheet.delete")}
          </button>
        </div>
      </div>
    </div>
  );
}
