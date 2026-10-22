import type { CSSProperties, ComponentType, ReactNode } from "react";
import {
  IconAlignCenter,
  IconAlignLeft,
  IconAlignRight,
  IconArrowDown,
  IconArrowBackUp,
  IconArrowForwardUp,
  IconArrowUp,
  IconArrowsMove,
  IconBrush,
  IconChartBar,
  IconCalendarEvent,
  IconChevronDown,
  IconChevronRight,
  IconCheck,
  IconClearAll,
  IconClipboard,
  IconClipboardCheck,
  IconClipboardText,
  IconClipboardTypography,
  IconClearFormatting,
  IconColorFilter,
  IconColumnInsertLeft,
  IconColumnInsertRight,
  IconColumnRemove,
  IconColumns,
  IconCopy,
  IconCut,
  IconDotsVertical,
  IconEraser,
  IconEye,
  IconEyeOff,
  IconFilter,
  IconFilterOff,
  IconFreezeRowColumn,
  IconFunction,
  IconGripVertical,
  IconFileDownload,
  IconFileUpload,
  IconLayoutAlignBottom,
  IconLayoutAlignMiddle,
  IconLayoutAlignTop,
  IconPaint,
  IconPlus,
  IconRowInsertBottom,
  IconRowInsertTop,
  IconRowRemove,
  IconRefresh,
  IconSearch,
  IconSettings,
  IconSortAZ,
  IconSortZA,
  IconTable,
  IconTablePlus,
  IconTextWrap,
  IconTextWrapDisabled,
  IconTrash,
  IconX,
} from "@tabler/icons-react";
import type { CellWrapStyle } from "./spreadsheet-ui-session";

const TOOLBAR_ICON_SIZE = 15;
const TOOLBAR_ICON_STROKE = 1.8;
const CHEVRON_ICON_SIZE = 12;
const CHEVRON_ICON_STROKE = 2.2;
const COMPACT_ICON_SIZE = 14;
const COMPACT_ICON_STROKE = 2;

function TablerToolbarIcon({
  icon: Icon,
  size = TOOLBAR_ICON_SIZE,
  stroke = TOOLBAR_ICON_STROKE,
  className = "",
}: {
  icon: ComponentType<{
    size?: number | string;
    stroke?: number | string;
    className?: string;
    "aria-hidden"?: boolean;
  }>;
  size?: number;
  stroke?: number;
  className?: string;
}) {
  return (
    <Icon
      size={size}
      stroke={stroke}
      className={`shrink-0 ${className}`.trim()}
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

function toolbarIcon(icon: Parameters<typeof TablerToolbarIcon>[0]["icon"], size = TOOLBAR_ICON_SIZE, stroke = TOOLBAR_ICON_STROKE) {
  return function ToolbarIcon({className = ""}: {className?: string} = {}) {
    return <TablerToolbarIcon icon={icon} size={size} stroke={stroke} className={className} />;
  };
}

export const UndoIcon = /* @__PURE__ */ toolbarIcon(IconArrowBackUp);

export const RedoIcon = /* @__PURE__ */ toolbarIcon(IconArrowForwardUp);

export const CopyIcon = /* @__PURE__ */ toolbarIcon(IconCopy);

export const CutIcon = /* @__PURE__ */ toolbarIcon(IconCut);

export const FormatPainterIcon = /* @__PURE__ */ toolbarIcon(IconBrush);

export const PasteIcon = /* @__PURE__ */ toolbarIcon(IconClipboard);

export const PasteSpecialIcon = /* @__PURE__ */ toolbarIcon(IconClipboardText);

export const PasteValuesIcon = PasteSpecialIcon;

export const PasteFormatsIcon = /* @__PURE__ */ toolbarIcon(IconClipboardTypography);

export const PasteFormulasIcon = /* @__PURE__ */ toolbarIcon(IconFunction);

export const PasteValidationIcon = /* @__PURE__ */ toolbarIcon(IconClipboardCheck);

export const PasteColumnWidthsIcon = /* @__PURE__ */ toolbarIcon(IconColumns);

export const TextToColumnsIcon = PasteColumnWidthsIcon;

export const TrimWhitespaceIcon = /* @__PURE__ */ toolbarIcon(IconEraser);

export const ClearContentIcon = TrimWhitespaceIcon;

export const HideIcon = /* @__PURE__ */ toolbarIcon(IconEyeOff);

export const ShowIcon = /* @__PURE__ */ toolbarIcon(IconEye);

export const FilterIcon = /* @__PURE__ */ toolbarIcon(IconFilter);

export const TimelineIcon = /* @__PURE__ */ toolbarIcon(IconCalendarEvent);

export const TableCreateIcon = /* @__PURE__ */ toolbarIcon(IconTablePlus);

export const ChartIcon = /* @__PURE__ */ toolbarIcon(IconChartBar);

export function PivotTableIcon() {
  return (
    <svg
      width="15"
      height="15"
      viewBox="0 0 15 15"
      aria-hidden="true"
      className="shrink-0"
    >
      <path
        d="M2 2.25h11v10.5H2zM2 5.5h11M5.5 2.25v10.5"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.25"
        strokeLinejoin="round"
      />
      <path
        d="M7.5 8h3M9.75 6.75 11 8 9.75 9.25"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.25"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}

export function RangeSelectIcon() {
  return <TablerToolbarIcon icon={IconTable} size={16} stroke={1.8} />;
}

export const ClearFilterIcon = /* @__PURE__ */ toolbarIcon(IconFilterOff);

export const FreezePaneIcon = /* @__PURE__ */ toolbarIcon(IconFreezeRowColumn);

export const GridlinesIcon = /* @__PURE__ */ toolbarIcon(IconTable);

export const DelimitedTextImportIcon = /* @__PURE__ */ toolbarIcon(IconFileUpload);

export const DelimitedTextExportIcon = /* @__PURE__ */ toolbarIcon(IconFileDownload);

export function SearchIcon() {
  return <TablerToolbarIcon icon={IconSearch} size={15} stroke={1.9} className="text-gray-400" />;
}

export const SortAscendingIcon = /* @__PURE__ */ toolbarIcon(IconSortAZ);

export const SortDescendingIcon = /* @__PURE__ */ toolbarIcon(IconSortZA);

export const RowInsertAboveIcon = /* @__PURE__ */ toolbarIcon(IconRowInsertTop);

export const RowInsertBelowIcon = /* @__PURE__ */ toolbarIcon(IconRowInsertBottom);

export const RowDeleteIcon = /* @__PURE__ */ toolbarIcon(IconRowRemove);

export const ColumnInsertLeftIcon = /* @__PURE__ */ toolbarIcon(IconColumnInsertLeft);

export const ColumnInsertRightIcon = /* @__PURE__ */ toolbarIcon(IconColumnInsertRight);

export const ColumnDeleteIcon = /* @__PURE__ */ toolbarIcon(IconColumnRemove);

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

export const GearIcon = /* @__PURE__ */ toolbarIcon(IconSettings);

export const ClearFormattingIcon = /* @__PURE__ */ toolbarIcon(IconClearFormatting);

export const ClearAllIcon = /* @__PURE__ */ toolbarIcon(IconClearAll);

export const ConditionalFormatIcon = /* @__PURE__ */ toolbarIcon(IconColorFilter);

export const ColorFilterIcon = ConditionalFormatIcon;

export const AddIcon = /* @__PURE__ */ toolbarIcon(IconPlus, COMPACT_ICON_SIZE, COMPACT_ICON_STROKE);

export const DeleteIcon = /* @__PURE__ */ toolbarIcon(IconTrash, COMPACT_ICON_SIZE, COMPACT_ICON_STROKE);
export const CloseIcon = /* @__PURE__ */ toolbarIcon(IconX, COMPACT_ICON_SIZE, COMPACT_ICON_STROKE);

export const MoreIcon = /* @__PURE__ */ toolbarIcon(IconDotsVertical, COMPACT_ICON_SIZE, COMPACT_ICON_STROKE);

export const RefreshIcon = /* @__PURE__ */ toolbarIcon(IconRefresh, COMPACT_ICON_SIZE, COMPACT_ICON_STROKE);

export const MoveIcon = /* @__PURE__ */ toolbarIcon(IconArrowsMove, COMPACT_ICON_SIZE, COMPACT_ICON_STROKE);

export const SourceIcon = /* @__PURE__ */ toolbarIcon(IconTable, COMPACT_ICON_SIZE, COMPACT_ICON_STROKE);

export const DragHandleIcon = /* @__PURE__ */ toolbarIcon(IconGripVertical, COMPACT_ICON_SIZE, COMPACT_ICON_STROKE);

export const MoveUpIcon = /* @__PURE__ */ toolbarIcon(IconArrowUp, COMPACT_ICON_SIZE, COMPACT_ICON_STROKE);

export const MoveDownIcon = /* @__PURE__ */ toolbarIcon(IconArrowDown, COMPACT_ICON_SIZE, COMPACT_ICON_STROKE);

export function TextColorIcon({ color }: { color: string | undefined }) {
  return (
    <span className="relative flex h-4 w-4 items-center justify-center">
      <FormatTextIcon className="font-semibold tracking-[-0.02em]">A</FormatTextIcon>
      <span
        className="absolute bottom-[-1px] left-1/2 h-[2.5px] w-[13px] -translate-x-1/2 rounded-full"
        style={{ backgroundColor: color ?? "#000000" }}
      />
    </span>
  );
}

export function FillColorIcon({ color }: { color: string | undefined }) {
  return (
    <span className="relative flex h-4 w-4 items-center justify-center">
      <TablerToolbarIcon icon={IconPaint} size={TOOLBAR_ICON_SIZE} stroke={1.9} />
      <span
        className="absolute bottom-[-1px] left-1/2 h-[2.5px] w-[13px] -translate-x-1/2 rounded-full"
        style={{ backgroundColor: color ?? "#9ca3af" }}
      />
    </span>
  );
}

export function AlignIcon({ type }: { type: "left" | "center" | "right" }) {
  const icon = type === "left" ? IconAlignLeft : type === "center" ? IconAlignCenter : IconAlignRight;
  return <TablerToolbarIcon icon={icon} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} />;
}

export function VerticalAlignIcon({ type }: { type: "top" | "middle" | "bottom" }) {
  const icon = type === "top"
    ? IconLayoutAlignTop
    : type === "middle"
      ? IconLayoutAlignMiddle
      : IconLayoutAlignBottom;
  return <TablerToolbarIcon icon={icon} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} />;
}

export function WrapStyleIcon({ value }: { value: CellWrapStyle }) {
  if (value === "wrap") {
    return <TablerToolbarIcon icon={IconTextWrap} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} />;
  }

  if (value === "clip") {
    return <TablerToolbarIcon icon={IconTextWrapDisabled} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} />;
  }

  return (
    <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true" className="shrink-0">
      <path d="M2 2.5v9" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
      <path d="M5 4h7M5 7h7M5 10h5" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
    </svg>
  );
}

// Border presets, drawn to Tabler's grid (as its border icons): the preset's edges solid, the others dotted.
const BORDER_LINES = {top: "M4 4h16", bottom: "M4 20h16", left: "M4 4v16", right: "M20 4v16", horizontal: "M4 12h16", vertical: "M12 4v16"};
type BorderLine = keyof typeof BORDER_LINES;
const BORDER_PRESET_LINES: Record<"all" | "outer" | "inner" | "horizontal" | "vertical" | "top" | "right" | "bottom" | "left" | "none", readonly BorderLine[]> = {
  all: ["top", "bottom", "left", "right", "horizontal", "vertical"], outer: ["top", "bottom", "left", "right"], inner: ["horizontal", "vertical"],
  horizontal: ["horizontal"], vertical: ["vertical"], top: ["top"], right: ["right"], bottom: ["bottom"], left: ["left"], none: [],
};

export function BorderPresetIcon({ preset }: { preset: keyof typeof BORDER_PRESET_LINES }) {
  const solid = BORDER_PRESET_LINES[preset];
  return (
    <svg width={COMPACT_ICON_SIZE} height={COMPACT_ICON_SIZE} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={COMPACT_ICON_STROKE}
      strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" className="shrink-0">
      {(Object.keys(BORDER_LINES) as BorderLine[]).map(line => <path key={line} d={BORDER_LINES[line]}
        {...(solid.includes(line) ? {} : {strokeDasharray: "0 4", opacity: 0.6})} />)}
    </svg>
  );
}

export const ChevronDownIcon = /* @__PURE__ */ toolbarIcon(IconChevronDown, CHEVRON_ICON_SIZE, CHEVRON_ICON_STROKE);

export const ChevronRightIcon = /* @__PURE__ */ toolbarIcon(IconChevronRight, CHEVRON_ICON_SIZE, CHEVRON_ICON_STROKE);

export const CheckIcon = /* @__PURE__ */ toolbarIcon(IconCheck, COMPACT_ICON_SIZE, COMPACT_ICON_STROKE);
