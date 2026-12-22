import type { CSSProperties, ComponentType, ReactNode } from "react";
import {
  IconAlertTriangle,
  IconAlignCenter,
  IconAlignLeft,
  IconAlignRight,
  IconArrowBackUp,
  IconArrowDown,
  IconArrowForwardUp,
  IconArrowLeft,
  IconArrowMerge,
  IconArrowRight,
  IconArrowUp,
  IconArrowsDown,
  IconArrowsMove,
  IconArrowsSplit,
  IconBorderAll,
  IconBraces,
  IconBrush,
  IconCalendar,
  IconCalendarEvent,
  IconChartBar,
  IconCheck,
  IconChevronDown,
  IconChevronRight,
  IconClearAll,
  IconClearFormatting,
  IconClipboard,
  IconClipboardCheck,
  IconClipboardText,
  IconClipboardTypography,
  IconClock,
  IconHistory,
  IconColorFilter,
  IconColumnInsertLeft,
  IconColumnInsertRight,
  IconColumnRemove,
  IconColumns,
  IconCopy,
  IconCopyOff,
  IconCrop,
  IconCurrencyDollar,
  IconCut,
  IconDeviceFloppy,
  IconDotsVertical,
  IconDownload,
  IconEraser,
  IconEye,
  IconEyeOff,
  IconFileDownload,
  IconFilePlus,
  IconFileSettings,
  IconFileText,
  IconFileTypeCsv,
  IconFileTypeXls,
  IconFileUpload,
  IconFilter,
  IconFilterOff,
  IconFolderOpen,
  IconBooks,
  IconFreezeRowColumn,
  IconFunction,
  IconGripVertical,
  IconHeading,
  IconLayoutAlignBottom,
  IconLayoutAlignMiddle,
  IconLayoutAlignTop,
  IconLayoutBoard,
  IconLayoutGrid,
  IconLayoutRows,
  IconLink,
  IconArrowsSort,
  IconChevronLeft,
  IconChevronUp,
  IconMenu2,
  IconMinus,
  IconSum,
  IconListCheck,
  IconMathFunction,
  IconNumbers,
  IconPaint,
  IconPalette,
  IconPercentage,
  IconPlus,
  IconPrinter,
  IconRefresh,
  IconRepeat,
  IconReplace,
  IconRowInsertBottom,
  IconRowInsertTop,
  IconRowRemove,
  IconSearch,
  IconListSearch,
  IconSeparatorHorizontal,
  IconSettings,
  IconSortAZ,
  IconSortZA,
  IconSparkles,
  IconTable,
  IconTableColumn,
  IconTablePlus,
  IconTableRow,
  IconTag,
  IconTargetArrow,
  IconTextSize,
  IconTextWrap,
  IconTextWrapDisabled,
  IconSpacingHorizontal,
  IconTableMinus,
  IconExternalLink,
  IconUnlink,
  IconLock,
  IconListTree,
  IconLayoutNavbar,
  IconTrash,
  IconTypography,
  IconX,
  IconZoomIn,
  IconZoomOut,
  IconZoomReset,
} from "@tabler/icons-react";
import type { CellWrapStyle } from "./spreadsheet-ui-session";
import { DEFAULT_TEXT_PICKER_COLOR } from "./controls/color-picker-primitives";

const TOOLBAR_ICON_SIZE = 15;
// One stroke width for every chrome icon (docs/ui-shell.md, "Icons"); custom glyphs use it on Tabler's 24x24 grid.
const ICON_STROKE = 1.8;
const CHEVRON_ICON_SIZE = 12;
const COMPACT_ICON_SIZE = 14;
const OUTLINE_ICON_SIZE = 10;

function TablerToolbarIcon({
  icon: Icon,
  size = TOOLBAR_ICON_SIZE,
  className = "",
}: {
  icon: ComponentType<{
    size?: number | string;
    stroke?: number | string;
    className?: string;
    "aria-hidden"?: boolean;
  }>;
  size?: number;
  className?: string;
}) {
  return (
    <Icon
      size={size}
      stroke={ICON_STROKE}
      className={`pointer-events-none shrink-0 ${className}`.trim()}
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
      className={`select-none text-body leading-none ${className}`.trim()}
      style={style}
    >
      {children}
    </span>
  );
}

function toolbarIcon(icon: Parameters<typeof TablerToolbarIcon>[0]["icon"], size = TOOLBAR_ICON_SIZE) {
  return function ToolbarIcon({className = ""}: {className?: string} = {}) {
    return <TablerToolbarIcon icon={icon} size={size} className={className} />;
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

export const TrimWhitespaceIcon = /* @__PURE__ */ toolbarIcon(IconSpacingHorizontal);

export const ClearContentIcon = /* @__PURE__ */ toolbarIcon(IconEraser);

export const HideIcon = /* @__PURE__ */ toolbarIcon(IconEyeOff);

export const ShowIcon = /* @__PURE__ */ toolbarIcon(IconEye);

export const FilterIcon = /* @__PURE__ */ toolbarIcon(IconFilter);

export const TimelineIcon = /* @__PURE__ */ toolbarIcon(IconCalendarEvent);

export const TableCreateIcon = /* @__PURE__ */ toolbarIcon(IconTablePlus);

export const ChartIcon = /* @__PURE__ */ toolbarIcon(IconChartBar);

export function PivotTableIcon() {
  return (
    <svg width={TOOLBAR_ICON_SIZE} height={TOOLBAR_ICON_SIZE} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={ICON_STROKE}
      strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" className="shrink-0">
      <path d="M3 4h18v16h-18zM3 9h18M9 4v16" />
      <path d="M12 14.5h5M15 12.5l2 2l-2 2" />
    </svg>
  );
}

export function RangeSelectIcon() {
  return <TablerToolbarIcon icon={IconTable} size={16} />;
}

export const ClearFilterIcon = /* @__PURE__ */ toolbarIcon(IconFilterOff);

export const FreezePaneIcon = /* @__PURE__ */ toolbarIcon(IconFreezeRowColumn);

export const GridlinesIcon = /* @__PURE__ */ toolbarIcon(IconTable);

export const DelimitedTextImportIcon = /* @__PURE__ */ toolbarIcon(IconFileUpload);

export const DelimitedTextExportIcon = /* @__PURE__ */ toolbarIcon(IconFileDownload);

export function SearchIcon() {
  return <TablerToolbarIcon icon={IconSearch} size={15} className="text-fg-muted" />;
}

/** The command finder ("Search commands"); Find keeps the magnifier. */
export const CommandFinderIcon = /* @__PURE__ */ toolbarIcon(IconListSearch);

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

export const AddIcon = /* @__PURE__ */ toolbarIcon(IconPlus, COMPACT_ICON_SIZE);

export const DeleteIcon = /* @__PURE__ */ toolbarIcon(IconTrash, COMPACT_ICON_SIZE);
export const CloseIcon = /* @__PURE__ */ toolbarIcon(IconX, COMPACT_ICON_SIZE);

export const MoreIcon = /* @__PURE__ */ toolbarIcon(IconDotsVertical, COMPACT_ICON_SIZE);

export const RefreshIcon = /* @__PURE__ */ toolbarIcon(IconRefresh, COMPACT_ICON_SIZE);

export const MoveIcon = /* @__PURE__ */ toolbarIcon(IconArrowsMove, COMPACT_ICON_SIZE);

export const SourceIcon = /* @__PURE__ */ toolbarIcon(IconTable, COMPACT_ICON_SIZE);

export const DragHandleIcon = /* @__PURE__ */ toolbarIcon(IconGripVertical, COMPACT_ICON_SIZE);

export const MoveUpIcon = /* @__PURE__ */ toolbarIcon(IconArrowUp, COMPACT_ICON_SIZE);

export const MoveDownIcon = /* @__PURE__ */ toolbarIcon(IconArrowDown, COMPACT_ICON_SIZE);

export function TextColorIcon({ color }: { color: string | undefined }) {
  return (
    <span className="relative flex h-4 w-4 items-center justify-center">
      <FormatTextIcon className="font-semibold tracking-[-0.02em]">A</FormatTextIcon>
      <span
        className="absolute bottom-[-1px] left-1/2 h-[2.5px] w-[13px] -translate-x-1/2 rounded-full"
        style={{ backgroundColor: color ?? DEFAULT_TEXT_PICKER_COLOR }}
      />
    </span>
  );
}

export function FillColorIcon({ color }: { color: string | undefined }) {
  return (
    <span className="relative flex h-4 w-4 items-center justify-center">
      <TablerToolbarIcon icon={IconPaint} size={TOOLBAR_ICON_SIZE} />
      <span
        className="absolute bottom-[-1px] left-1/2 h-[2.5px] w-[13px] -translate-x-1/2 rounded-full"
        style={{ backgroundColor: color ?? "var(--color-fg-muted)" }}
      />
    </span>
  );
}

export function AlignIcon({ type }: { type: "left" | "center" | "right" }) {
  const icon = type === "left" ? IconAlignLeft : type === "center" ? IconAlignCenter : IconAlignRight;
  return <TablerToolbarIcon icon={icon} size={COMPACT_ICON_SIZE} />;
}

export function VerticalAlignIcon({ type }: { type: "top" | "middle" | "bottom" }) {
  const icon = type === "top"
    ? IconLayoutAlignTop
    : type === "middle"
      ? IconLayoutAlignMiddle
      : IconLayoutAlignBottom;
  return <TablerToolbarIcon icon={icon} size={COMPACT_ICON_SIZE} />;
}

export function WrapStyleIcon({ value }: { value: CellWrapStyle }) {
  if (value === "wrap") {
    return <TablerToolbarIcon icon={IconTextWrap} size={COMPACT_ICON_SIZE} />;
  }

  if (value === "clip") {
    return <TablerToolbarIcon icon={IconTextWrapDisabled} size={COMPACT_ICON_SIZE} />;
  }

  return (
    <svg width={COMPACT_ICON_SIZE} height={COMPACT_ICON_SIZE} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={ICON_STROKE}
      strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" className="shrink-0">
      <path d="M4 4v16M8 7h12M8 12h12M8 17h8" />
    </svg>
  );
}

// Decimal places, drawn to Tabler's grid: a decimal point, one or two zeros and the direction arrow.
export function DecimalPlacesIcon({direction}: {direction: "decrease" | "increase"}) {
  return (
    <svg width={TOOLBAR_ICON_SIZE} height={TOOLBAR_ICON_SIZE} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={ICON_STROKE}
      strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" className="shrink-0">
      {direction === "decrease"
        ? <path d="M3 17v.01M8.5 7a2.5 2.5 0 0 1 2.5 2.5v5a2.5 2.5 0 0 1 -5 0v-5a2.5 2.5 0 0 1 2.5 -2.5zM21 12h-7m3 -3l-3 3l3 3" />
        : <path d="M2 17v.01M6.5 7a2 2 0 0 1 2 2v6a2 2 0 0 1 -4 0v-6a2 2 0 0 1 2 -2zM12.5 7a2 2 0 0 1 2 2v6a2 2 0 0 1 -4 0v-6a2 2 0 0 1 2 -2zM17 12h5m-3 -3l3 3l-3 3" />}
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
    <svg width={COMPACT_ICON_SIZE} height={COMPACT_ICON_SIZE} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={ICON_STROKE}
      strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" className="shrink-0">
      {(Object.keys(BORDER_LINES) as BorderLine[]).map(line => <path key={line} d={BORDER_LINES[line]}
        {...(solid.includes(line) ? {} : {strokeDasharray: "0 4", opacity: 0.6})} />)}
    </svg>
  );
}

// Menu and command icons (Tabler, the shared toolbar size and stroke).
export const ArrowDownIcon = /* @__PURE__ */ toolbarIcon(IconArrowDown);
export const ArrowLeftIcon = /* @__PURE__ */ toolbarIcon(IconArrowLeft);
export const ArrowMergeIcon = /* @__PURE__ */ toolbarIcon(IconArrowMerge);
export const ArrowRightIcon = /* @__PURE__ */ toolbarIcon(IconArrowRight);
export const ArrowUpIcon = /* @__PURE__ */ toolbarIcon(IconArrowUp);
export const ArrowsDownIcon = /* @__PURE__ */ toolbarIcon(IconArrowsDown);
export const ArrowsSplitIcon = /* @__PURE__ */ toolbarIcon(IconArrowsSplit);
export const BorderAllIcon = /* @__PURE__ */ toolbarIcon(IconBorderAll);
export const BracesIcon = /* @__PURE__ */ toolbarIcon(IconBraces);
export const CalendarIcon = /* @__PURE__ */ toolbarIcon(IconCalendar);
export const ClockIcon = /* @__PURE__ */ toolbarIcon(IconClock);
export const HistoryIcon = /* @__PURE__ */ toolbarIcon(IconHistory);
export const CropIcon = /* @__PURE__ */ toolbarIcon(IconCrop);
export const CurrencyDollarIcon = /* @__PURE__ */ toolbarIcon(IconCurrencyDollar);
export const DeviceFloppyIcon = /* @__PURE__ */ toolbarIcon(IconDeviceFloppy);
/** File > Save a copy: a file leaving the browser, distinct from Save's floppy. */
export const FileDownloadIcon = /* @__PURE__ */ toolbarIcon(IconFileDownload);
export const DownloadIcon = /* @__PURE__ */ toolbarIcon(IconDownload);
export const EyeIcon = /* @__PURE__ */ toolbarIcon(IconEye);
export const FilePlusIcon = /* @__PURE__ */ toolbarIcon(IconFilePlus);
export const FileSettingsIcon = /* @__PURE__ */ toolbarIcon(IconFileSettings);
export const FileTextIcon = /* @__PURE__ */ toolbarIcon(IconFileText);
export const FileTypeCsvIcon = /* @__PURE__ */ toolbarIcon(IconFileTypeCsv);
export const FileTypeXlsIcon = /* @__PURE__ */ toolbarIcon(IconFileTypeXls);
export const FolderOpenIcon = /* @__PURE__ */ toolbarIcon(IconFolderOpen);
export const LibraryIcon = /* @__PURE__ */ toolbarIcon(IconBooks);
export const HeadingIcon = /* @__PURE__ */ toolbarIcon(IconHeading);
export const LayoutBoardIcon = /* @__PURE__ */ toolbarIcon(IconLayoutBoard);
export const LayoutGridIcon = /* @__PURE__ */ toolbarIcon(IconLayoutGrid);
export const LayoutRowsIcon = /* @__PURE__ */ toolbarIcon(IconLayoutRows);
export const MenuBarIcon = /* @__PURE__ */ toolbarIcon(IconLayoutNavbar);
export const WarningIcon = /* @__PURE__ */ toolbarIcon(IconAlertTriangle);
export const ListCheckIcon = /* @__PURE__ */ toolbarIcon(IconListCheck);
export const MathFunctionIcon = /* @__PURE__ */ toolbarIcon(IconMathFunction);
export const NumbersIcon = /* @__PURE__ */ toolbarIcon(IconNumbers);
export const PercentageIcon = /* @__PURE__ */ toolbarIcon(IconPercentage);
export const PrinterIcon = /* @__PURE__ */ toolbarIcon(IconPrinter);
export const RepeatIcon = /* @__PURE__ */ toolbarIcon(IconRepeat);
export const ReplaceIcon = /* @__PURE__ */ toolbarIcon(IconReplace);
export const SeparatorHorizontalIcon = /* @__PURE__ */ toolbarIcon(IconSeparatorHorizontal);
export const SparklesIcon = /* @__PURE__ */ toolbarIcon(IconSparkles);
export const TableColumnIcon = /* @__PURE__ */ toolbarIcon(IconTableColumn);
export const TablePlusIcon = /* @__PURE__ */ toolbarIcon(IconTablePlus);
export const TableMinusIcon = /* @__PURE__ */ toolbarIcon(IconTableMinus);
export const TableRowIcon = /* @__PURE__ */ toolbarIcon(IconTableRow);
export const TagIcon = /* @__PURE__ */ toolbarIcon(IconTag);
export const TargetArrowIcon = /* @__PURE__ */ toolbarIcon(IconTargetArrow);
export const TextSizeIcon = /* @__PURE__ */ toolbarIcon(IconTextSize);
export const TypographyIcon = /* @__PURE__ */ toolbarIcon(IconTypography);
export const ZoomInIcon = /* @__PURE__ */ toolbarIcon(IconZoomIn);
export const ZoomOutIcon = /* @__PURE__ */ toolbarIcon(IconZoomOut);
export const ZoomResetIcon = /* @__PURE__ */ toolbarIcon(IconZoomReset);
export const PaletteIcon = /* @__PURE__ */ toolbarIcon(IconPalette);
export const RemoveDuplicatesIcon = /* @__PURE__ */ toolbarIcon(IconCopyOff);
export const LinkIcon = /* @__PURE__ */ toolbarIcon(IconLink);
export const ExternalLinkIcon = /* @__PURE__ */ toolbarIcon(IconExternalLink);
export const UnlinkIcon = /* @__PURE__ */ toolbarIcon(IconUnlink);
export const LockIcon = /* @__PURE__ */ toolbarIcon(IconLock);
export const OutlineIcon = /* @__PURE__ */ toolbarIcon(IconListTree);
export const SortIcon = /* @__PURE__ */ toolbarIcon(IconArrowsSort, COMPACT_ICON_SIZE);
export const SumIcon = /* @__PURE__ */ toolbarIcon(IconSum);
export const SheetListIcon = /* @__PURE__ */ toolbarIcon(IconMenu2);
export const MinusIcon = /* @__PURE__ */ toolbarIcon(IconMinus, COMPACT_ICON_SIZE);

/** The +/- toggle in the outline gutter: small enough for its renderer-sized box. */
export function OutlineToggleIcon({expand}: {expand: boolean}) {
  return <TablerToolbarIcon icon={expand ? IconPlus : IconMinus} size={OUTLINE_ICON_SIZE} />;
}

export const ChevronDownIcon = /* @__PURE__ */ toolbarIcon(IconChevronDown, CHEVRON_ICON_SIZE);

export const ChevronRightIcon = /* @__PURE__ */ toolbarIcon(IconChevronRight, CHEVRON_ICON_SIZE);

export const ChevronLeftIcon = /* @__PURE__ */ toolbarIcon(IconChevronLeft, CHEVRON_ICON_SIZE);

export const ChevronUpIcon = /* @__PURE__ */ toolbarIcon(IconChevronUp, CHEVRON_ICON_SIZE);

export const CheckIcon = /* @__PURE__ */ toolbarIcon(IconCheck, COMPACT_ICON_SIZE);
