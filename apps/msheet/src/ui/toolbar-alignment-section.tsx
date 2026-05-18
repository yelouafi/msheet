import {
  AlignIcon,
  VerticalAlignIcon,
} from "./icons";
import {
  Separator,
  ToolButton,
} from "./toolbar-primitives";
import { WrapPicker } from "./toolbar-wrap-picker";
import { useUiStrings } from "./ui-i18n";
import type { ToolbarFormattingStoreBridge } from "./use-toolbar-formatting-store-bridge";

interface ToolbarAlignmentSectionProps {
  formatting: ToolbarFormattingStoreBridge;
}

export function ToolbarAlignmentSection({
  formatting,
}: ToolbarAlignmentSectionProps) {
  const { t } = useUiStrings();
  const formattingModel = {
    ...formatting.viewModel.formatting,
    ...formatting.actions.formatting,
  };
  const horizontalAligns = new Map(
    formattingModel.horizontalAligns.map((option) => [option.align, option]),
  );
  const verticalAligns = new Map(
    formattingModel.verticalAligns.map((option) => [option.verticalAlign, option]),
  );
  const alignLeft = horizontalAligns.get("left");
  const alignCenter = horizontalAligns.get("center");
  const alignRight = horizontalAligns.get("right");
  const alignTop = verticalAligns.get("top");
  const alignMiddle = verticalAligns.get("middle");
  const alignBottom = verticalAligns.get("bottom");

  return (
    <>
      <ToolButton
        title={t("toolbar.alignLeft")}
        active={alignLeft?.active}
        disabled={!alignLeft?.enabled}
        onClick={() => alignLeft ? formattingModel.dispatchCommand(alignLeft.command) : undefined}
      >
        <AlignIcon type="left" />
      </ToolButton>
      <ToolButton
        title={t("toolbar.alignCenter")}
        active={alignCenter?.active}
        disabled={!alignCenter?.enabled}
        onClick={() => alignCenter ? formattingModel.dispatchCommand(alignCenter.command) : undefined}
      >
        <AlignIcon type="center" />
      </ToolButton>
      <ToolButton
        title={t("toolbar.alignRight")}
        active={alignRight?.active}
        disabled={!alignRight?.enabled}
        onClick={() => alignRight ? formattingModel.dispatchCommand(alignRight.command) : undefined}
      >
        <AlignIcon type="right" />
      </ToolButton>
      <Separator />
      <ToolButton
        title={t("toolbar.alignTop")}
        active={alignTop?.active}
        disabled={!alignTop?.enabled}
        onClick={() => alignTop ? formattingModel.dispatchCommand(alignTop.command) : undefined}
      >
        <VerticalAlignIcon type="top" />
      </ToolButton>
      <ToolButton
        title={t("toolbar.alignMiddle")}
        active={alignMiddle?.active}
        disabled={!alignMiddle?.enabled}
        onClick={() => alignMiddle ? formattingModel.dispatchCommand(alignMiddle.command) : undefined}
      >
        <VerticalAlignIcon type="middle" />
      </ToolButton>
      <ToolButton
        title={t("toolbar.alignBottom")}
        active={alignBottom?.active}
        disabled={!alignBottom?.enabled}
        onClick={() => alignBottom ? formattingModel.dispatchCommand(alignBottom.command) : undefined}
      >
        <VerticalAlignIcon type="bottom" />
      </ToolButton>
      <Separator />
      <WrapPicker
        options={formattingModel.wrapStyles}
        value={formattingModel.currentWrapStyle}
        onSelect={(command) => formattingModel.dispatchCommand(command)}
      />
      <Separator />
    </>
  );
}
