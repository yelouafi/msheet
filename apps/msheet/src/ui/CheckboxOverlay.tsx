import { memo } from "react";
import type { GridCheckboxOverlayViewModel } from "./spreadsheet-ui-renderer";
import { useDataValidationDropdownActions } from "./use-data-validation-dropdown-model";
import { useUiStrings } from "./ui-i18n";

interface CheckboxOverlayProps {
  models: readonly GridCheckboxOverlayViewModel[];
}

export const CheckboxOverlay = memo(function CheckboxOverlay({ models }: CheckboxOverlayProps) {
  const { t } = useUiStrings();
  const dispatchCommand = useDataValidationDropdownActions();

  return (
    <>
      {models.map((model) => {
        const { readModel } = model;
        const status = readModel.state === "checked"
          ? t("dataValidation.checkboxChecked")
          : readModel.state === "blank"
            ? t("dataValidation.checkboxBlank")
            : t("dataValidation.checkboxUnchecked");
        return (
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
              dispatchCommand(readModel.toggleCommand);
            }}
          />
        );
      })}
    </>
  );
});
