import type {
  CSSProperties,
  ChangeEventHandler,
  FocusEventHandler,
  KeyboardEventHandler,
  MouseEventHandler,
  PointerEventHandler,
  RefObject,
} from "react";
import { CELL_EDITOR_BORDER_WIDTH } from "./cell-text-layout";
import type { FormulaRefTextSegment } from "./spreadsheet-ui-session";

interface CellEditorSurfaceProps {
  cellHeight: number;
  cellWidth: number;
  editValue: string;
  editorContainerStyle: CSSProperties;
  editorHeight: number;
  editorTextStyle: CSSProperties;
  editorWidth: number;
  formulaRefTextSegments: readonly FormulaRefTextSegment[];
  inputRef: RefObject<HTMLTextAreaElement | null>;
  textColor: string;
  onBlur: FocusEventHandler<HTMLTextAreaElement>;
  onChange: ChangeEventHandler<HTMLTextAreaElement>;
  onClick: MouseEventHandler<HTMLTextAreaElement>;
  onFocus: FocusEventHandler<HTMLTextAreaElement>;
  onKeyDown: KeyboardEventHandler<HTMLTextAreaElement>;
  onKeyUp: KeyboardEventHandler<HTMLTextAreaElement>;
  onPointerDown: PointerEventHandler<HTMLTextAreaElement>;
}

export function CellEditorSurface({
  cellHeight,
  cellWidth,
  editValue,
  editorContainerStyle,
  editorHeight,
  editorTextStyle,
  editorWidth,
  formulaRefTextSegments,
  inputRef,
  textColor,
  onBlur,
  onChange,
  onClick,
  onFocus,
  onKeyDown,
  onKeyUp,
  onPointerDown,
}: CellEditorSurfaceProps) {
  const hasColoredRefs = formulaRefTextSegments.length > 0;

  return (
    <div
      className="pointer-events-auto absolute z-10"
      style={{
        ...editorContainerStyle,
        pointerEvents: "auto",
        position: "absolute",
        zIndex: 10,
      }}
    >
      {hasColoredRefs ? (
        <div
          aria-hidden="true"
          className="absolute inset-0 pointer-events-none overflow-hidden whitespace-pre"
          style={{
            ...editorTextStyle,
            boxSizing: "border-box",
            border: `${CELL_EDITOR_BORDER_WIDTH}px solid #2563eb`,
            color: textColor,
            backgroundColor: "white",
          }}
        >
          {formulaRefTextSegments.map((seg, index) => (
            <span key={index} style={{ color: seg.color ?? textColor }}>
              {seg.text}
            </span>
          ))}
        </div>
      ) : null}
      <textarea
        ref={inputRef}
        aria-label="Cell editor"
        wrap="off"
        className="absolute left-0 top-0 resize-none overflow-hidden whitespace-pre outline-none"
        rows={1}
        spellCheck={false}
        style={{
          ...editorTextStyle,
          border: `${CELL_EDITOR_BORDER_WIDTH}px solid #2563eb`,
          boxSizing: "border-box",
          minWidth: `${cellWidth}px`,
          width: `${editorWidth}px`,
          minHeight: `${cellHeight}px`,
          height: `${editorHeight}px`,
          color: hasColoredRefs ? "transparent" : textColor,
          caretColor: textColor,
          pointerEvents: "auto",
          position: "absolute",
          backgroundColor: hasColoredRefs ? "transparent" : "white",
        }}
        value={editValue}
        onBlur={onBlur}
        onChange={onChange}
        onClick={onClick}
        onFocus={onFocus}
        onKeyDown={onKeyDown}
        onKeyUp={onKeyUp}
        onPointerDown={onPointerDown}
      />
    </div>
  );
}
