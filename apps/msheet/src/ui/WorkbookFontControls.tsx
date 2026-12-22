import type {ReactNode} from "react";
import {FontFamilyPicker} from "./controls/FontFamilyPicker";
import {FontSizeInput} from "./controls/FontSizeInput";
import {ToolbarAdaptiveGroup} from "./WorkbookToolbar";
import type {getWorkbookToolbarFormattingReadModel, WorkbookSession} from "./spreadsheet-ui-session";

const CompactGroup = ({children}: {children: ReactNode}) => <ToolbarAdaptiveGroup priority="compact" continues>{children}</ToolbarAdaptiveGroup>;
/** The size box stays inline after its steps and the font family; it leaves the row only in narrow windows. */
const EssentialGroup = ({children}: {children: ReactNode}) => <ToolbarAdaptiveGroup priority="essential" continues>{children}</ToolbarAdaptiveGroup>;

/** The toolbar's font family and size: the shared format controls over the selection's formatting read model. */
export function WorkbookFontControls({model, onCommand}: {
  model: ReturnType<typeof getWorkbookToolbarFormattingReadModel>;
  onCommand(command: Parameters<WorkbookSession["execute"]>[0]): void;
}) {
  const rules = model.fontSizeRules;
  return <>
    <ToolbarAdaptiveGroup priority="compact" continues>
      <FontFamilyPicker value={model.activeCellFormat?.fontFamily} disabled={!model.enabled}
        onChange={fontFamily => onCommand({kind: "session.formatSelection", format: {fontFamily: fontFamily ?? null}})} />
    </ToolbarAdaptiveGroup>
    <FontSizeInput value={model.currentFontSize} defaultSize={rules.default} decimalSeparator={rules.decimalSeparator} steps={model.fontSizeSteps}
      disabled={!model.enabled} resetKey={model.activeCellLabel} StepGroup={CompactGroup} InputGroup={EssentialGroup}
      onCommit={fontSize => onCommand({kind: "session.formatSelection", format: {fontSize}})}
      onStep={delta => {const step = model.fontSizeSteps.find(option => option.delta === delta); if (step) onCommand(step.command);}} />
  </>;
}
