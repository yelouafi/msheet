import type {ReactNode} from "react";
import {getWorkbookFormatOptionsReadModel, type CellFormat} from "../spreadsheet-ui-session";
import {AlignIcon, VerticalAlignIcon} from "../icons";
import {useUiStrings} from "../kit/ui-language";
import {ToolButton} from "../toolbar-primitives";

type HorizontalAlign = NonNullable<CellFormat["align"]>;
type VerticalAlign = NonNullable<CellFormat["verticalAlign"]>;

const {horizontalAligns, verticalAligns} = getWorkbookFormatOptionsReadModel();
const labels = {left: "toolbar.alignLeft", center: "toolbar.alignCenter", right: "toolbar.alignRight",
  top: "toolbar.alignTop", middle: "toolbar.alignMiddle", bottom: "toolbar.alignBottom"} as const;

type AlignmentButtonsProps =
  | {axis: "horizontal"; value: HorizontalAlign | undefined; disabled?: boolean; onSelect(align: HorizontalAlign): void}
  | {axis: "vertical"; value: VerticalAlign | undefined; disabled?: boolean; onSelect(align: VerticalAlign): void};

/** One toggle button per alignment of an axis, pressed for the current one. What a press means is the caller's. */
export function AlignmentButtons(props: AlignmentButtonsProps) {
  const {t} = useUiStrings();
  const select = props.onSelect as (align: HorizontalAlign | VerticalAlign) => void;
  const button = (align: HorizontalAlign | VerticalAlign, icon: ReactNode) => <ToolButton key={align} title={t(labels[align])}
    active={props.value === align} disabled={props.disabled} onClick={() => select(align)}>{icon}</ToolButton>;
  return <>{props.axis === "horizontal"
    ? horizontalAligns.map(align => button(align, <AlignIcon type={align} />))
    : verticalAligns.map(align => button(align, <VerticalAlignIcon type={align} />))}</>;
}
