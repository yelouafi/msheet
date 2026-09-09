import type { WorkbookCheckboxOverlayViewModel } from "./spreadsheet-ui-renderer";
import { resolveDisplayLanguage, type DisplayLanguageSetting } from "./display-language";
import { getUiMessage } from "./ui-messages";

interface WorkbookCheckboxOverlayProps {
  models: readonly WorkbookCheckboxOverlayViewModel[];
  displayLanguage?: DisplayLanguageSetting;
  dispatchCommand(command: WorkbookCheckboxOverlayViewModel["readModel"]["toggleCommand"]): void;
}
/** Browser controls over renderer placements and session command descriptors. */
export function WorkbookCheckboxOverlay({models, displayLanguage, dispatchCommand}: WorkbookCheckboxOverlayProps) {
  const language = resolveDisplayLanguage({displayLanguage});
  return <>{models.map(model => {
    const checkbox = model.readModel;
    const status = getUiMessage(language, checkbox.state === "checked" ? "dataValidation.checkboxChecked"
      : checkbox.state === "blank" ? "dataValidation.checkboxBlank" : "dataValidation.checkboxUnchecked");
    return <div key={model.id} style={{...model.paneRect, position: "absolute", zIndex: 2, pointerEvents: "none", overflow: "hidden"}}>
      <button type="button" role="checkbox" disabled={!checkbox.canToggle} aria-checked={checkbox.state === "checked"}
        aria-label={`${getUiMessage(language, "dataValidation.checkboxLabel")}: ${status}`}
        data-testid={`data-validation-checkbox-${checkbox.coord.row}-${checkbox.coord.col}`}
        className="outline-none focus-visible:ring-2 focus-visible:ring-green-700/60"
        style={{...model.buttonRect, position: "absolute", pointerEvents: "auto", border: 0, background: "transparent", padding: 0}}
        onPointerDown={event => event.stopPropagation()}
        onClick={event => {event.stopPropagation(); dispatchCommand(checkbox.toggleCommand);}} />
    </div>;
  })}</>;
}
