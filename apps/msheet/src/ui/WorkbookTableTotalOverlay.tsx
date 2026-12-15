import type { WorkbookTableTotalOverlayViewModel } from "./spreadsheet-ui-renderer";
import { resolveDisplayLanguage, type DisplayLanguageSetting } from "./display-language";
import { getUiMessage } from "./ui-messages";
import { TABLE_TOTAL_FUNCTION_LABEL_KEYS } from "./table-total-functions";

interface Props {
  model: WorkbookTableTotalOverlayViewModel;
  displayLanguage?: DisplayLanguageSetting;
  dispatchCommand(command: NonNullable<WorkbookTableTotalOverlayViewModel>["readModel"]["options"][number]["command"]): void;
}

export function WorkbookTableTotalOverlay({model, displayLanguage, dispatchCommand}: Props) {
  if (!model) return null;
  const language = resolveDisplayLanguage({displayLanguage}), total = model.readModel;
  return <div style={{...model.paneRect, position: "absolute", pointerEvents: "none", overflow: "hidden", zIndex: 3}}>
    <select key={model.id} aria-label={getUiMessage(language, "toolbar.tableTotalFunction")} data-testid="workbook-table-total-function"
      value={total.selected} disabled={!total.enabled}
      style={{...model.buttonRect, position: "absolute", pointerEvents: "auto", background: "var(--color-surface)", color: "var(--color-fg-secondary)", fontSize: 12, padding: 0}}
      onPointerDown={event => event.stopPropagation()}
      onChange={event => {const option = total.options.find(option => option.id === event.currentTarget.value); if (option) dispatchCommand(option.command);}}>
      {total.customFormula && <option value="custom" disabled>{total.customFormula}</option>}
      {total.options.map(option => <option key={option.id} value={option.id}>{getUiMessage(language, TABLE_TOTAL_FUNCTION_LABEL_KEYS[option.id])}</option>)}
    </select>
  </div>;
}
