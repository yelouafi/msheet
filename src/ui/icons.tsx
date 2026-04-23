import type { ComponentType } from "react";
import {
  IconArrowBackUp,
  IconArrowForwardUp,
  IconBold,
  IconChevronDown,
  IconClearFormatting,
  IconItalic,
  IconSettings,
  IconStrikethrough,
  IconUnderline,
} from "@tabler/icons-react";

const TOOLBAR_ICON_SIZE = 15;
const TOOLBAR_ICON_STROKE = 1.8;
const CHEVRON_ICON_SIZE = 12;
const CHEVRON_ICON_STROKE = 2.2;

function TablerToolbarIcon({
  icon: Icon,
  size = TOOLBAR_ICON_SIZE,
  stroke = TOOLBAR_ICON_STROKE,
}: {
  icon: ComponentType<{
    size?: number | string;
    stroke?: number | string;
    className?: string;
    "aria-hidden"?: boolean;
  }>;
  size?: number;
  stroke?: number;
}) {
  return (
    <Icon
      size={size}
      stroke={stroke}
      className="shrink-0"
      aria-hidden
    />
  );
}

export function UndoIcon() {
  return <TablerToolbarIcon icon={IconArrowBackUp} />;
}

export function RedoIcon() {
  return <TablerToolbarIcon icon={IconArrowForwardUp} />;
}

export function BoldIcon() {
  return <TablerToolbarIcon icon={IconBold} />;
}

export function ItalicIcon() {
  return <TablerToolbarIcon icon={IconItalic} />;
}

export function UnderlineIcon() {
  return <TablerToolbarIcon icon={IconUnderline} />;
}

export function StrikethroughIcon() {
  return <TablerToolbarIcon icon={IconStrikethrough} />;
}

export function GearIcon() {
  return <TablerToolbarIcon icon={IconSettings} />;
}

export function ClearFormattingIcon() {
  return <TablerToolbarIcon icon={IconClearFormatting} />;
}

export function ChevronDownIcon() {
  return <TablerToolbarIcon icon={IconChevronDown} size={CHEVRON_ICON_SIZE} stroke={CHEVRON_ICON_STROKE} />;
}
