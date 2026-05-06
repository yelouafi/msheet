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
  const fmt = formatting.activeCellFormat;

  return (
    <>
      <ToolButton title={t("toolbar.alignLeft")} active={fmt?.align === "left"} onClick={() => formatting.formatSelectedCells({ align: "left" })}>
        <AlignIcon type="left" />
      </ToolButton>
      <ToolButton title={t("toolbar.alignCenter")} active={fmt?.align === "center"} onClick={() => formatting.formatSelectedCells({ align: "center" })}>
        <AlignIcon type="center" />
      </ToolButton>
      <ToolButton title={t("toolbar.alignRight")} active={fmt?.align === "right"} onClick={() => formatting.formatSelectedCells({ align: "right" })}>
        <AlignIcon type="right" />
      </ToolButton>
      <Separator />
      <ToolButton title={t("toolbar.alignTop")} active={fmt?.verticalAlign === "top"} onClick={() => formatting.formatSelectedCells({ verticalAlign: "top" })}>
        <VerticalAlignIcon type="top" />
      </ToolButton>
      <ToolButton title={t("toolbar.alignMiddle")} active={fmt?.verticalAlign === "middle"} onClick={() => formatting.formatSelectedCells({ verticalAlign: "middle" })}>
        <VerticalAlignIcon type="middle" />
      </ToolButton>
      <ToolButton title={t("toolbar.alignBottom")} active={fmt?.verticalAlign === "bottom"} onClick={() => formatting.formatSelectedCells({ verticalAlign: "bottom" })}>
        <VerticalAlignIcon type="bottom" />
      </ToolButton>
      <Separator />
      <WrapPicker
        value={formatting.currentWrapStyle}
        onChange={(wrapStyle) => formatting.formatSelectedCells({ wrapStyle })}
      />
      <Separator />
    </>
  );
}
