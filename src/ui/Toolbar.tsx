import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { cellKey } from "../engine/core/cell-address";
import { getSelectionBounds } from "../engine/selection/selection-model";
import { doBoundsIntersect, normalizeBounds } from "../engine/merge-model";

function useActiveCellFormat() {
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    const cell = sheet?.cells[cellKey(s.selection.activeCell.row, s.selection.activeCell.col)];
    return cell?.format;
  });
}

export function Toolbar() {
  const formatSelectedCells = useSpreadsheetStore((s) => s.formatSelectedCells);
  const mergeSelectedCells = useSpreadsheetStore((s) => s.mergeSelectedCells);
  const splitSelectedCells = useSpreadsheetStore((s) => s.splitSelectedCells);
  const undo = useSpreadsheetStore((s) => s.undo);
  const redo = useSpreadsheetStore((s) => s.redo);
  const fmt = useActiveCellFormat();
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
