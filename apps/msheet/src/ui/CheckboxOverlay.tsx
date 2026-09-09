import { memo } from "react";
import type { GridCheckboxOverlayViewModel, WorkbookCheckboxOverlayViewModel } from "./spreadsheet-ui-renderer";
import { useCheckboxOverlayToggle } from "./use-checkbox-overlay-actions";
import { useUiStrings } from "./ui-i18n";

type CheckboxOverlayProps = {
  models: readonly GridCheckboxOverlayViewModel[];
  dispatchCommand?: never;
} | {
  models: readonly WorkbookCheckboxOverlayViewModel[];
  dispatchCommand: (command: WorkbookCheckboxOverlayViewModel["readModel"]["toggleCommand"]) => void;
};

export const CheckboxOverlay = memo(function CheckboxOverlay({ models, dispatchCommand }: CheckboxOverlayProps) {
  const { t } = useUiStrings();
  const toggleCheckbox = useCheckboxOverlayToggle();

  return (
    <>
      {models.map((model) => {
        const { readModel } = model;
        const status = readModel.state === "checked"
          ? t("dataValidation.checkboxChecked")
          : readModel.state === "blank"
            ? t("dataValidation.checkboxBlank")
            : t("dataValidation.checkboxUnchecked");
        const button = (
          <button
            key={model.id}
            type="button"
            role="checkbox"
            aria-checked={readModel.state === "checked"}
            aria-label={`${t("dataValidation.checkboxLabel")}: ${status}`}
            className="pointer-events-auto absolute flex items-center justify-center border-0 bg-transparent p-0 outline-none focus-visible:ring-2 focus-visible:ring-green-700/60"
            data-testid={`data-validation-checkbox-${readModel.coord.row}-${readModel.coord.col}`}
            style={{
              height: `${model.buttonRect.height}px`,
              left: `${model.buttonRect.left}px`,
              top: `${model.buttonRect.top}px`,
              width: `${model.buttonRect.width}px`,
            }}
            onPointerDown={(event) => event.stopPropagation()}
            onMouseDown={(event) => event.stopPropagation()}
            onClick={(event) => {
              event.stopPropagation();
              if ("paneRect" in model) dispatchCommand?.(model.readModel.toggleCommand);
              else toggleCheckbox(readModel.coord);
            }}
          />
        );
        return "paneRect" in model ? (
          <div key={model.id} className="pointer-events-none absolute overflow-hidden" style={{
            left: model.paneRect.left, top: model.paneRect.top, width: model.paneRect.width, height: model.paneRect.height,
          }}>
            {button}
          </div>
        ) : button;
      })}
    </>
  );
});
