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

export function UndoIcon() {
  return <TablerToolbarIcon icon={IconArrowBackUp} />;
}

export function RedoIcon() {
  return <TablerToolbarIcon icon={IconArrowForwardUp} />;
}

export function CopyIcon() {
  return <TablerToolbarIcon icon={IconCopy} />;
}

export function CutIcon() {
  return <TablerToolbarIcon icon={IconCut} />;
}

export function FormatPainterIcon() {
  return <TablerToolbarIcon icon={IconBrush} />;
}

export function PasteIcon() {
  return <TablerToolbarIcon icon={IconClipboard} />;
}

export function PasteSpecialIcon() {
  return <TablerToolbarIcon icon={IconClipboardText} />;
}

export function PasteValuesIcon() {
  return <TablerToolbarIcon icon={IconClipboardText} />;
}

export function PasteFormatsIcon() {
  return <TablerToolbarIcon icon={IconClipboardTypography} />;
}

export function PasteFormulasIcon() {
  return <TablerToolbarIcon icon={IconFunction} />;
}

export function PasteValidationIcon() {
  return <TablerToolbarIcon icon={IconClipboardCheck} />;
}

export function PasteColumnWidthsIcon() {
  return <TablerToolbarIcon icon={IconColumns} />;
}

export function TextToColumnsIcon() {
  return <TablerToolbarIcon icon={IconColumns} />;
}

export function TrimWhitespaceIcon() {
  return <TablerToolbarIcon icon={IconEraser} />;
}

export function ClearContentIcon() {
  return <TablerToolbarIcon icon={IconEraser} />;
}

export function HideIcon() {
  return <TablerToolbarIcon icon={IconEyeOff} />;
}

export function ShowIcon() {
  return <TablerToolbarIcon icon={IconEye} />;
}

export function FilterIcon() {
  return <TablerToolbarIcon icon={IconFilter} />;
}

export function TimelineIcon() {
  return <TablerToolbarIcon icon={IconCalendarEvent} />;
}

export function TableCreateIcon() {
  return <TablerToolbarIcon icon={IconTablePlus} />;
}

export function ChartIcon() {
  return <TablerToolbarIcon icon={IconChartBar} />;
}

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

export function ClearFilterIcon() {
  return <TablerToolbarIcon icon={IconFilterOff} />;
}

export function FreezePaneIcon() {
  return <TablerToolbarIcon icon={IconFreezeRowColumn} />;
}

export function GridlinesIcon() {
  return <TablerToolbarIcon icon={IconTable} />;
}

export function DelimitedTextImportIcon() {
  return <TablerToolbarIcon icon={IconFileUpload} />;
}

export function DelimitedTextExportIcon() {
  return <TablerToolbarIcon icon={IconFileDownload} />;
}

export function SearchIcon() {
  return <TablerToolbarIcon icon={IconSearch} size={15} stroke={1.9} className="text-gray-400" />;
}

export function SortAscendingIcon() {
  return <TablerToolbarIcon icon={IconSortAZ} />;
}

export function SortDescendingIcon() {
  return <TablerToolbarIcon icon={IconSortZA} />;
}

export function RowInsertAboveIcon() {
  return <TablerToolbarIcon icon={IconRowInsertTop} />;
}

export function RowInsertBelowIcon() {
  return <TablerToolbarIcon icon={IconRowInsertBottom} />;
}

export function RowDeleteIcon() {
  return <TablerToolbarIcon icon={IconRowRemove} />;
}

export function ColumnInsertLeftIcon() {
  return <TablerToolbarIcon icon={IconColumnInsertLeft} />;
}

export function ColumnInsertRightIcon() {
  return <TablerToolbarIcon icon={IconColumnInsertRight} />;
}

export function ColumnDeleteIcon() {
  return <TablerToolbarIcon icon={IconColumnRemove} />;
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

export function ClearAllIcon() {
  return <TablerToolbarIcon icon={IconClearAll} />;
}

export function ConditionalFormatIcon() {
  return <TablerToolbarIcon icon={IconColorFilter} />;
}

export function ColorFilterIcon() {
  return <TablerToolbarIcon icon={IconColorFilter} />;
}

export function AddIcon({ className = "" }: { className?: string } = {}) {
  return <TablerToolbarIcon icon={IconPlus} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} className={className} />;
}

export function DeleteIcon({ className = "" }: { className?: string } = {}) {
  return <TablerToolbarIcon icon={IconTrash} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} className={className} />;
}

export function MoreIcon({ className = "" }: { className?: string } = {}) {
  return <TablerToolbarIcon icon={IconDotsVertical} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} className={className} />;
}

export function RefreshIcon({ className = "" }: { className?: string } = {}) {
  return <TablerToolbarIcon icon={IconRefresh} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} className={className} />;
}

export function MoveIcon({ className = "" }: { className?: string } = {}) {
  return <TablerToolbarIcon icon={IconArrowsMove} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} className={className} />;
}

export function SourceIcon({ className = "" }: { className?: string } = {}) {
  return <TablerToolbarIcon icon={IconTable} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} className={className} />;
}

export function DragHandleIcon({ className = "" }: { className?: string } = {}) {
  return <TablerToolbarIcon icon={IconGripVertical} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} className={className} />;
}

export function MoveUpIcon({ className = "" }: { className?: string } = {}) {
  return <TablerToolbarIcon icon={IconArrowUp} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} className={className} />;
}

export function MoveDownIcon({ className = "" }: { className?: string } = {}) {
  return <TablerToolbarIcon icon={IconArrowDown} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} className={className} />;
}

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

export function ChevronDownIcon({ className = "" }: { className?: string } = {}) {
  return <TablerToolbarIcon icon={IconChevronDown} size={CHEVRON_ICON_SIZE} stroke={CHEVRON_ICON_STROKE} className={className} />;
}

export function ChevronRightIcon({ className = "" }: { className?: string } = {}) {
  return <TablerToolbarIcon icon={IconChevronRight} size={CHEVRON_ICON_SIZE} stroke={CHEVRON_ICON_STROKE} className={className} />;
}

export function CheckIcon({ className = "" }: { className?: string } = {}) {
  return <TablerToolbarIcon icon={IconCheck} size={COMPACT_ICON_SIZE} stroke={COMPACT_ICON_STROKE} className={className} />;
}
