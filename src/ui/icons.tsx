import type { CSSProperties, ComponentType, ReactNode } from "react";
import {
  IconArrowBackUp,
  IconArrowForwardUp,
  IconChevronDown,
  IconClearFormatting,
  IconSettings,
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

function FormatTextIcon({
  children,
  className = "",
  style,
}: {
  children: ReactNode;
  className?: string;
  style?: CSSProperties;
}) {
  return (
    <span
      aria-hidden="true"
      className={`select-none text-[14px] leading-none ${className}`.trim()}
      style={style}
    >
      {children}
    </span>
  );
}

export function UndoIcon() {
  return <TablerToolbarIcon icon={IconArrowBackUp} />;
}

export function RedoIcon() {
  return <TablerToolbarIcon icon={IconArrowForwardUp} />;
}

export function BoldIcon() {
  return <FormatTextIcon className="font-semibold tracking-[-0.02em]">B</FormatTextIcon>;
}

export function ItalicIcon() {
  return <FormatTextIcon className="font-medium italic">I</FormatTextIcon>;
}

export function UnderlineIcon() {
  return (
    <FormatTextIcon
      className="font-medium underline"
      style={{ textUnderlineOffset: "1.5px", textDecorationThickness: "1.25px" }}
    >
      U
    </FormatTextIcon>
  );
}

export function StrikethroughIcon() {
  return (
    <FormatTextIcon
      className="font-medium line-through"
      style={{ textDecorationThickness: "1.25px" }}
    >
      S
    </FormatTextIcon>
  );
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
