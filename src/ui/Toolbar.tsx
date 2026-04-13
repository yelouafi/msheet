import { useEffect, useId, useRef, useState } from "react";
import type { CellWrapStyle } from "../engine/core/types";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { cellKey } from "../engine/core/cell-address";
import { getSelectionBounds } from "../engine/selection/selection-model";
import { doBoundsIntersect, normalizeBounds } from "../engine/merge-model";
import {
  BORDER_PRESET_OPTIONS,
  BORDER_WIDTH_OPTIONS,
  DEFAULT_BORDER_COLOR,
  DEFAULT_BORDER_WIDTH,
  hasBorderEdgesInBounds,
  type BorderPreset,
} from "../engine/formatting";

function useActiveCellFormat() {
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    const cell = sheet?.cells[cellKey(s.selection.activeCell.row, s.selection.activeCell.col)];
    return cell?.format;
  });
}

export function Toolbar() {
  const formatSelectedCells = useSpreadsheetStore((s) => s.formatSelectedCells);
  const nextBorderColor = useSpreadsheetStore((s) => s.nextBorderColor);
  const nextBorderWidth = useSpreadsheetStore((s) => s.nextBorderWidth);
  const setNextBorderColor = useSpreadsheetStore((s) => s.setNextBorderColor);
  const setNextBorderWidth = useSpreadsheetStore((s) => s.setNextBorderWidth);
  const applyBorderPreset = useSpreadsheetStore((s) => s.applyBorderPreset);
  const mergeSelectedCells = useSpreadsheetStore((s) => s.mergeSelectedCells);
  const splitSelectedCells = useSpreadsheetStore((s) => s.splitSelectedCells);
  const undo = useSpreadsheetStore((s) => s.undo);
  const redo = useSpreadsheetStore((s) => s.redo);
  const fmt = useActiveCellFormat();
  const currentWrapStyle = fmt?.wrapStyle ?? "overflow";
  const canMerge = useSpreadsheetStore((s) => {
    const bounds = normalizeBounds(getSelectionBounds(s.selection));
    return (
      bounds.topLeft.row !== bounds.bottomRight.row ||
      bounds.topLeft.col !== bounds.bottomRight.col
    );
  });
  const hasMerge = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    if (!sheet) return false;
    const bounds = normalizeBounds(getSelectionBounds(s.selection));
    return Object.values(sheet.merges ?? {}).some((region) =>
      doBoundsIntersect(bounds, normalizeBounds(region)),
    );
  });
  const hasSelectionBorders = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    if (!sheet) return false;
    return hasBorderEdgesInBounds(
      sheet.borderEdges,
      normalizeBounds(getSelectionBounds(s.selection)),
    );
  });

  return (
    <div className="flex items-center h-[34px] border-b border-gray-300 bg-gray-50 px-2 gap-1">
      <ToolButton title="Undo (Ctrl+Z)" onClick={undo}>&#x21B6;</ToolButton>
      <ToolButton title="Redo (Ctrl+Shift+Z)" onClick={redo}>&#x21B7;</ToolButton>
      <Separator />

      <ToolButton title="Bold (Ctrl+B)" active={!!fmt?.bold} onClick={() => formatSelectedCells({ bold: !fmt?.bold })}>
        <b>B</b>
      </ToolButton>
      <ToolButton title="Italic (Ctrl+I)" active={!!fmt?.italic} onClick={() => formatSelectedCells({ italic: !fmt?.italic })}>
        <i>I</i>
      </ToolButton>
      <Separator />

      <ToolButton title="Align Left" active={fmt?.align === "left"} onClick={() => formatSelectedCells({ align: "left" })}>
        <AlignIcon type="left" />
      </ToolButton>
      <ToolButton title="Align Center" active={fmt?.align === "center"} onClick={() => formatSelectedCells({ align: "center" })}>
        <AlignIcon type="center" />
      </ToolButton>
      <ToolButton title="Align Right" active={fmt?.align === "right"} onClick={() => formatSelectedCells({ align: "right" })}>
        <AlignIcon type="right" />
      </ToolButton>
      <Separator />
      <ToolButton title="Align Top" active={fmt?.verticalAlign === "top"} onClick={() => formatSelectedCells({ verticalAlign: "top" })}>
        <VerticalAlignIcon type="top" />
      </ToolButton>
      <ToolButton title="Align Middle" active={fmt?.verticalAlign === "middle"} onClick={() => formatSelectedCells({ verticalAlign: "middle" })}>
        <VerticalAlignIcon type="middle" />
      </ToolButton>
      <ToolButton title="Align Bottom" active={fmt?.verticalAlign === "bottom"} onClick={() => formatSelectedCells({ verticalAlign: "bottom" })}>
        <VerticalAlignIcon type="bottom" />
      </ToolButton>
      <Separator />
      <WrapPicker
        value={currentWrapStyle}
        onChange={(wrapStyle) => formatSelectedCells({ wrapStyle })}
      />
      <BorderPicker
        active={hasSelectionBorders}
        color={nextBorderColor}
        width={nextBorderWidth}
        onColorChange={setNextBorderColor}
        onWidthChange={setNextBorderWidth}
        onApply={applyBorderPreset}
      />
      <Separator />

      <ToolButton title="Merge selected cells" active={hasMerge} disabled={!canMerge} onClick={mergeSelectedCells}>
        Merge
      </ToolButton>
      <ToolButton title="Split merged cells in selection" disabled={!hasMerge} onClick={splitSelectedCells}>
        Split
      </ToolButton>
      <Separator />

      <label className="relative" title="Text Color">
        <span className="text-[13px] font-bold px-1 cursor-pointer hover:bg-gray-200 rounded" style={{ color: fmt?.textColor ?? "#000" }}>A</span>
        <input
          type="color"
          className="absolute inset-0 opacity-0 cursor-pointer w-full h-full"
          value={fmt?.textColor ?? "#000000"}
          onChange={(e) => formatSelectedCells({ textColor: e.target.value })}
        />
      </label>
      <label className="relative" title="Background Color">
        <span className="text-[13px] px-1 cursor-pointer hover:bg-gray-200 rounded" style={{ backgroundColor: fmt?.bgColor ?? "#ffff00" }}>&#x25A0;</span>
        <input
          type="color"
          className="absolute inset-0 opacity-0 cursor-pointer w-full h-full"
          value={fmt?.bgColor ?? "#ffff00"}
          onChange={(e) => formatSelectedCells({ bgColor: e.target.value })}
        />
      </label>
    </div>
  );
}

function ToolButton({
  children,
  onClick,
  title,
  active,
  disabled,
}: {
  children: React.ReactNode;
  onClick: () => void;
  title: string;
  active?: boolean;
  disabled?: boolean;
}) {
  return (
    <button
      className={`px-2 py-1 text-[13px] rounded min-w-[28px] h-[26px] flex items-center justify-center ${
        disabled
          ? "text-gray-400 cursor-not-allowed"
          : "hover:bg-gray-200 active:bg-gray-300"
      } ${active ? "bg-gray-200" : ""}`}
      onClick={onClick}
      title={title}
      disabled={disabled}
    >
      {children}
    </button>
  );
}

function Separator() {
  return <div className="w-px h-[20px] bg-gray-300 mx-1" />;
}

function AlignIcon({ type }: { type: "left" | "center" | "right" }) {
  const lines = type === "left"
    ? [12, 8, 10]
    : type === "center"
      ? [10, 12, 8]
      : [8, 10, 12];
  return (
    <svg width="14" height="12" viewBox="0 0 14 12">
      {lines.map((w, i) => (
        <rect
          key={i}
          x={type === "right" ? 14 - w : type === "center" ? (14 - w) / 2 : 0}
          y={i * 4 + 1}
          width={w}
          height={2}
          fill="currentColor"
        />
      ))}
    </svg>
  );
}

function VerticalAlignIcon({ type }: { type: "top" | "middle" | "bottom" }) {
  const y = type === "top" ? 1 : type === "middle" ? 5 : 9;
  return (
    <svg width="14" height="12" viewBox="0 0 14 12">
      <rect x="1" y="0.5" width="12" height="11" rx="1" fill="none" stroke="currentColor" strokeOpacity="0.35" />
      <rect x="2" y={y} width="10" height="2" fill="currentColor" />
    </svg>
  );
}

function WrapPicker({
  value,
  onChange,
}: {
  value: CellWrapStyle;
  onChange: (value: CellWrapStyle) => void;
}) {
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const options: Array<{ value: CellWrapStyle; label: string }> = [
    { value: "overflow", label: "Overflow" },
    { value: "wrap", label: "Wrap" },
    { value: "clip", label: "Clip" },
  ];

  useEffect(() => {
    if (!open) return;

    const handlePointerDown = (event: MouseEvent) => {
      if (rootRef.current?.contains(event.target as Node)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") setOpen(false);
    };

    document.addEventListener("mousedown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [open]);

  return (
    <div ref={rootRef} className="relative">
      <button
        className={`px-2 py-1 text-[13px] rounded min-w-[28px] h-[26px] flex items-center justify-center gap-1 hover:bg-gray-200 active:bg-gray-300 ${
          value !== "overflow" ? "bg-gray-200" : ""
        }`}
        onClick={() => setOpen((next) => !next)}
        title="Text wrapping"
        aria-label="Text wrapping"
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <WrapStyleIcon value={value} />
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label="Text wrapping options"
          className="absolute left-0 top-full z-40 mt-1 w-[136px] rounded-md border border-gray-300 bg-white p-1 shadow-lg"
        >
          {options.map((option) => {
            const selected = option.value === value;
            return (
              <button
                key={option.value}
                role="menuitemradio"
                aria-checked={selected}
                className="flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-[12px] hover:bg-gray-100"
                onClick={() => {
                  onChange(option.value);
                  setOpen(false);
                }}
              >
                <span className="w-3 shrink-0 text-[12px] text-blue-600" aria-hidden="true">
                  {selected ? "\u2713" : ""}
                </span>
                <WrapStyleIcon value={option.value} />
                <span>{option.label}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}

function WrapStyleIcon({ value }: { value: CellWrapStyle }) {
  if (value === "wrap") {
    return (
      <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true" className="shrink-0">
        <path d="M2 2.5v9" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
        <path d="M5 4h6" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
        <path d="M5 7h4a2 2 0 1 1 0 4H7.5" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
        <path d="M7.5 9.6 5.7 11l1.8 1.4" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
      </svg>
    );
  }

  if (value === "clip") {
    return (
      <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true" className="shrink-0">
        <path d="M2 2.5v9M12 2.5v9" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
        <path d="M4.5 4h5M4.5 10h5" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
      </svg>
    );
  }

  return (
    <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true" className="shrink-0">
      <path d="M2 2.5v9" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
      <path d="M5 4h7M5 7h7M5 10h5" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
    </svg>
  );
}

function BorderPicker({
  active,
  color,
  width,
  onColorChange,
  onWidthChange,
  onApply,
}: {
  active: boolean;
  color: string;
  width: number;
  onColorChange: (color: string) => void;
  onWidthChange: (width: number) => void;
  onApply: (preset: BorderPreset) => void;
}) {
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();

  useEffect(() => {
    if (!open) return;

    const handlePointerDown = (event: MouseEvent) => {
      if (rootRef.current?.contains(event.target as Node)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") setOpen(false);
    };

    document.addEventListener("mousedown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [open]);

  return (
    <div ref={rootRef} className="relative">
      <button
        className={`px-2 py-1 text-[13px] rounded min-w-[28px] h-[26px] flex items-center justify-center gap-1 hover:bg-gray-200 active:bg-gray-300 ${
          active ? "bg-gray-200" : ""
        }`}
        onClick={() => setOpen((value) => !value)}
        title="Borders"
        aria-label="Borders"
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <BorderButtonIcon color={color} width={width} />
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          className="absolute left-0 top-full z-40 mt-1 w-[170px] rounded-md border border-gray-300 bg-white p-1 shadow-lg"
        >
          <div className="flex items-center gap-2 rounded px-2 py-1.5">
            <label className="flex min-w-0 items-center gap-2 text-[12px] text-gray-700">
              <span className="shrink-0">Color</span>
              <input
                aria-label="Border Color"
                type="color"
                className="h-6 w-8 cursor-pointer rounded border border-gray-300 bg-white p-0"
                value={color}
                onChange={(e) => onColorChange(e.target.value)}
              />
            </label>
            <label className="flex min-w-0 items-center gap-2 text-[12px] text-gray-700">
              <span className="shrink-0">Thickness</span>
              <select
                aria-label="Border Thickness"
                className="h-6 min-w-0 rounded border border-gray-300 bg-white px-1 text-[12px]"
                value={String(width)}
                onChange={(e) => onWidthChange(Number(e.target.value))}
              >
                {BORDER_WIDTH_OPTIONS.map((option) => (
                  <option key={option.value} value={option.value}>
                    {option.label}
                  </option>
                ))}
              </select>
            </label>
          </div>
          <div className="my-1 h-px bg-gray-200" />
          {BORDER_PRESET_OPTIONS.map((option) => (
            <button
              key={option.value}
              role="menuitem"
              className="flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-[12px] hover:bg-gray-100"
              onClick={() => {
                onApply(option.value);
                setOpen(false);
              }}
            >
              <BorderPresetIcon preset={option.value} color={color} width={width} />
              <span>{option.label}</span>
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
}

function BorderButtonIcon({
  color = DEFAULT_BORDER_COLOR,
  width = DEFAULT_BORDER_WIDTH,
}: {
  color?: string;
  width?: number;
}) {
  return (
    <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true">
      <rect x="2" y="2" width="10" height="10" fill="none" stroke="#9ca3af" strokeWidth="1" />
      <path d="M2 11.5h10" stroke={color} strokeWidth={Math.min(width + 0.5, 3.5)} />
    </svg>
  );
}

function ChevronDownIcon() {
  return (
    <svg width="8" height="8" viewBox="0 0 8 8" aria-hidden="true">
      <path d="M1.5 2.5 4 5.5l2.5-3" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function BorderPresetIcon({
  preset,
  color = DEFAULT_BORDER_COLOR,
  width = DEFAULT_BORDER_WIDTH,
}: {
  preset: BorderPreset;
  color?: string;
  width?: number;
}) {
  const stroke = color;
  const strokeWidth = Math.min(width + 0.2, 3.2);

  return (
    <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true" className="shrink-0">
      <rect x="1.5" y="1.5" width="11" height="11" fill="none" stroke="#d1d5db" strokeWidth="1" />
      {(preset === "all" || preset === "outer") ? (
        <rect x="1.5" y="1.5" width="11" height="11" fill="none" stroke={stroke} strokeWidth={strokeWidth} />
      ) : null}
      {(preset === "all" || preset === "inner") ? (
        <>
          <path d="M7 2v10" stroke={stroke} strokeWidth={strokeWidth} />
          <path d="M2 7h10" stroke={stroke} strokeWidth={strokeWidth} />
        </>
      ) : null}
      {preset === "top" ? <path d="M2 2h10" stroke={stroke} strokeWidth={strokeWidth} /> : null}
      {preset === "right" ? <path d="M12 2v10" stroke={stroke} strokeWidth={strokeWidth} /> : null}
      {preset === "bottom" ? <path d="M2 12h10" stroke={stroke} strokeWidth={strokeWidth} /> : null}
      {preset === "left" ? <path d="M2 2v10" stroke={stroke} strokeWidth={strokeWidth} /> : null}
      {preset === "none" ? (
        <path d="M2 2 12 12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
      ) : null}
    </svg>
  );
}
